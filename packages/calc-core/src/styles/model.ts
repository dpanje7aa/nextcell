/**
 * Per-workbook formatting model: the resolved style table (cellXfs, plus combinations
 * created by table styles), per-cell style ids for a range (cell, row and column default
 * styles, tables), sheet layouts, conditional formats and what is not reproduced.
 */
import type { CellStyle, FormattingIssue, RangeStyles, SheetLayout, StylePatch, WorkbookStyles } from '../contract.js';
import { applyPatchToStyle, patchKey } from '../edit/stylePatch.js';
import { formatArea, parseArea, type Area } from '../refs.js';
import { emptyLayout, type RawSheet, type RawTable, type RawWorkbook } from '../xlsx/reader.js';
import { readStyleSheet, sheetLayoutOf, type StyleSheet } from '../xlsx/styles.js';
import { parseConditionalFormats } from '../xlsx/cf.js';
import { applyTableStyle, builtinTableLook, customTableLook, tableCellStyle, type TableLook } from './tables.js';
import { ConditionalFormats, type CfHost } from './conditional.js';

/** Largest range getStyles answers in one call. */
export const MAX_STYLE_RANGE_CELLS = 250_000;

interface SheetModel {
  raw: RawSheet;
  /** Column default styles: [min, max, style]. */
  colStyles: Array<[number, number, number]>;
  tables: Array<{ t: RawTable; area: Area; look: TableLook; index: number }>;
  layout?: SheetLayout;
}

export class StyleModel {
  readonly ss: StyleSheet;
  private styles: CellStyle[];
  private intern = new Map<string, number>();
  private sheets = new Map<number, SheetModel>();
  private issues: FormattingIssue[] = [];
  cf: ConditionalFormats;
  private cfRules = new Map<number, { name: string; rules: ReturnType<typeof parseConditionalFormats> }>();

  /**
   * `loaded` maps engine sheet index → the raw sheet (worksheets only). The conditional formats
   * are installed through `host` immediately; the caller recalculates afterwards.
   */
  constructor(raw: RawWorkbook, loaded: Map<number, RawSheet>, host: CfHost) {
    this.ss = readStyleSheet(raw.stylesXml, raw.themeXml);
    this.styles = this.ss.xfs.slice();
    for (const note of this.ss.notes) this.issues.push({ sheet: '', range: '', what: 'cell styles', reason: note });
    this.cf = new ConditionalFormats(host, this.dxfHasFill);
    let tableIndex = 0;
    for (const [idx, rs] of loaded) {
      const colStyles: Array<[number, number, number]> = [];
      for (const c of rs.layout.cols) if (c.style !== undefined && c.style > 0) colStyles.push([c.min, c.max, c.style]);
      const tables: SheetModel['tables'] = [];
      for (const t of rs.tables) {
        let area: Area;
        try {
          area = parseArea(t.ref);
        } catch {
          continue;
        }
        const name = t.style?.name ?? '';
        let look: TableLook | null = name ? customTableLook(name, this.ss) ?? builtinTableLook(name, this.ss.ctx) : {};
        if (!look) {
          this.issues.push({ sheet: rs.name, range: t.ref, what: `table style ${name}`, reason: 'not reproduced: only its header row is shown bold' });
          look = { header: { font: { bold: true } } };
        }
        tables.push({ t, area, look, index: tableIndex++ });
      }
      this.sheets.set(idx, { raw: rs, colStyles, tables });
      if (rs.layout.hasDrawing) this.issues.push({ sheet: rs.name, range: '', what: 'charts, pictures or shapes', reason: 'the sheet has embedded drawings (charts, pictures, shapes or text boxes); NextCell does not show them' });
      if (rs.layout.hasLegacyDrawing) this.issues.push({ sheet: rs.name, range: '', what: 'comments or form controls', reason: 'cell comments, notes and form controls are not shown' });
      const rules = parseConditionalFormats(rs.layout.conditional, rs.layout.conditionalX14, this.ss.ctx);
      this.cfRules.set(idx, { name: rs.name, rules });
      this.cf.addSheet(idx, rs.name, rules);
    }
  }

  private dxfHasFill = (id: number): boolean => !!this.ss.dxfs[id]?.fill;

  /** Re-install every conditional format (after the host's scratch sheet was removed, e.g. by saveAs). */
  resetConditional(host: CfHost): void {
    this.cf = new ConditionalFormats(host, this.dxfHasFill);
    for (const [idx, { name, rules }] of this.cfRules) this.cf.addSheet(idx, name, rules);
  }

  workbookStyles(): WorkbookStyles {
    return { styles: this.styles.slice(), dxfs: this.ss.dxfs, defaultFont: this.ss.defaultFont, maxDigitWidthPx: this.ss.maxDigitWidthPx };
  }

  /** Layout of a sheet as the file has it; sheets added in the app get the workbook's defaults. */
  sheetLayout(sheet: number, name?: string): SheetLayout {
    const m = this.sheets.get(sheet);
    if (!m) return sheetLayoutOf(name ?? '', emptyLayout(), this.ss);
    m.layout ??= sheetLayoutOf(m.raw.name, m.raw.layout, this.ss);
    return m.layout;
  }

  /** Style id of `baseId` with an in-app patch on top (interned; reported through RangeStyles.added). */
  combine(baseId: number, patch: StylePatch): number {
    const key = `p|${baseId}|${patchKey(patch)}`;
    let id = this.intern.get(key);
    if (id === undefined) {
      id = this.styles.length;
      this.styles.push(applyPatchToStyle(this.styles[baseId] ?? {}, patch));
      this.intern.set(key, id);
    }
    return id;
  }

  /** The style with this id (for comparisons). */
  style(id: number): CellStyle {
    return this.styles[id] ?? {};
  }

  formattingIssues(): FormattingIssue[] {
    return [...this.issues, ...this.cf.issues];
  }

  /** Style id of one cell: its own style, else the row's, else the column's; tables on top. */
  private styleId(m: SheetModel, r: number, c: number): number {
    const cell = m.raw.cells.get(`${r}:${c}`);
    let id = 0;
    if (cell) id = cell.styleIndex ?? 0;
    else {
      const rowS = m.raw.layout.rows.get(r)?.s;
      if (rowS !== undefined) id = rowS;
      else for (const [a, b, s] of m.colStyles) if (c >= a && c <= b) { id = s; break; }
    }
    if (id < 0 || id >= this.ss.xfs.length) id = 0;
    for (const t of m.tables) {
      if (r < t.area.r1 || r > t.area.r2 || c < t.area.c1 || c > t.area.c2) continue;
      const look = tableCellStyle(t.t, t.look, r, c);
      if (!look || !Object.keys(look).length) break;
      const key = `${id}|${JSON.stringify(look)}`;
      let combined = this.intern.get(key);
      if (combined === undefined) {
        const st = applyTableStyle(this.styles[id]!, look, this.ss.defaultFont.color);
        combined = this.styles.length;
        this.styles.push(st);
        this.intern.set(key, combined);
      }
      return combined;
    }
    return id;
  }

  /**
   * Style ids for a range. Table styles create combined styles on first use; `added` lists
   * styles created by this call so a client holding an earlier workbookStyles() can extend it.
   */
  getStyles(sheet: number, range: string, overlay?: (row: number, col: number) => StylePatch | undefined): RangeStyles {
    const m = this.sheets.get(sheet);
    const a = parseArea(range);
    const n = (a.r2 - a.r1 + 1) * (a.c2 - a.c1 + 1);
    if (n > MAX_STYLE_RANGE_CELLS) throw new Error(`Range ${range} is too large for styles (${n} cells); ask for the visible range`);
    const before = this.styles.length;
    const ids: number[][] = [];
    for (let r = a.r1; r <= a.r2; r++) {
      const row: number[] = new Array(a.c2 - a.c1 + 1);
      for (let c = a.c1; c <= a.c2; c++) {
        const base = m ? this.styleId(m, r, c) : 0;
        const p = overlay?.(r, c);
        row[c - a.c1] = p ? this.combine(base, p) : base;
      }
      ids.push(row);
    }
    const out: RangeStyles = { range: formatArea(a), ids, conditional: m ? this.cf.evaluate(sheet, a) : [] };
    if (this.styles.length > before) out.added = this.styles.slice(before).map((s, i) => [before + i, s]);
    return out;
  }
}
