import { createRequire } from 'node:module';
import type { Engine, EngineDefinedName, EngineFactory, EngineStylePatch, EngineValue } from './engine.js';

type IronCalcModule = typeof import('@ironcalc/nodejs');
type IcModel = InstanceType<IronCalcModule['Model']>;

const require = createRequire(import.meta.url);
let mod: IronCalcModule | null = null;
function ironcalc(): IronCalcModule {
  if (!mod) mod = require('@ironcalc/nodejs') as IronCalcModule;
  return mod;
}

// IronCalc CellType enum values (const enum in the typings, so not importable).
const CT_NUMBER = 1;
const CT_TEXT = 2;
const CT_BOOL = 4;
const CT_ERROR = 16;

class IronCalcEngine implements Engine {
  readonly name = 'ironcalc';
  private closed = false;
  constructor(private model: IcModel) {}

  private m(): IcModel {
    if (this.closed) throw new Error('Workbook is closed');
    return this.model;
  }

  sheetNames(): string[] {
    return this.m().getWorksheetsProperties().map((p) => p.name);
  }
  sheetIndex(name: string): number {
    const lower = name.toLowerCase();
    return this.sheetNames().findIndex((n) => n.toLowerCase() === lower);
  }
  getValue(sheet: number, row: number, col: number): EngineValue {
    const m = this.m();
    const v = m.getCellValue(sheet, row, col);
    if (v === null || v === undefined) return { type: 'empty', value: null };
    // Numbers and booleans need no second call into the engine: only a string can be text or an error.
    if (typeof v === 'number') return { type: 'number', value: v };
    if (typeof v === 'boolean') return { type: 'boolean', value: v };
    const t = m.getCellType(sheet, row, col) as unknown as number;
    if (t === CT_ERROR) return { type: 'error', value: String(v) };
    if (t === CT_BOOL || typeof v === 'boolean') return { type: 'boolean', value: Boolean(v) };
    if (t === CT_TEXT || typeof v === 'string') return { type: 'string', value: String(v) };
    if (t === CT_NUMBER || typeof v === 'number') return { type: 'number', value: Number(v) };
    return { type: 'string', value: String(v) };
  }
  getFormula(sheet: number, row: number, col: number): string | null {
    return this.m().getCellFormula(sheet, row, col) ?? null;
  }
  getFormatted(sheet: number, row: number, col: number): string {
    return this.m().getFormattedCellValue(sheet, row, col);
  }
  getNumberFormat(sheet: number, row: number, col: number): string | null {
    try {
      return this.m().getCellStyle(sheet, row, col).num_fmt ?? null;
    } catch {
      return null;
    }
  }
  setNumberFormat(sheet: number, row: number, col: number, code: string): void {
    const m = this.m();
    const style = m.getCellStyle(sheet, row, col);
    if (style.num_fmt === code) return;
    m.setCellStyle(sheet, row, col, { ...style, num_fmt: code });
  }
  setInput(sheet: number, row: number, col: number, input: string): void {
    this.m().setUserInput(sheet, row, col, input);
  }
  setNumber(sheet: number, row: number, col: number, value: number): void {
    this.m().updateCellWithNumber(sheet, row, col, value);
  }
  setText(sheet: number, row: number, col: number, value: string): void {
    this.m().updateCellWithText(sheet, row, col, value);
  }
  setBoolean(sheet: number, row: number, col: number, value: boolean): void {
    this.m().updateCellWithBool(sheet, row, col, value);
  }
  setFormula(sheet: number, row: number, col: number, formula: string): void {
    this.m().updateCellWithFormula(sheet, row, col, formula.startsWith('=') ? formula : '=' + formula);
  }
  clear(sheet: number, row: number, col: number): void {
    this.m().clearCellContents(sheet, row, col);
  }
  evaluate(): void {
    this.m().evaluate();
  }
  dimensions(sheet: number) {
    const m = this.m();
    const cells = m.getAllCells().filter(([s]) => s === sheet);
    if (cells.length === 0) return null;
    let minRow = Infinity, maxRow = 0, minCol = Infinity, maxCol = 0;
    for (const [, r, c] of cells) {
      if (r < minRow) minRow = r;
      if (r > maxRow) maxRow = r;
      if (c < minCol) minCol = c;
      if (c > maxCol) maxCol = c;
    }
    return { minRow, maxRow, minCol, maxCol };
  }
  allCells(): Array<[number, number, number]> {
    return this.m().getAllCells();
  }
  definedNames(): EngineDefinedName[] {
    return this.m().getDefinedNameList().map((d) => ({ name: d.name, scope: d.scope ?? null, formula: d.formula }));
  }
  addSheet(name: string): number {
    this.m().addSheet(name);
    return this.sheetIndex(name);
  }
  deleteSheet(sheet: number): void {
    this.m().deleteSheet(sheet);
  }
  hideSheet(sheet: number): void {
    this.m().setSheetState(sheet, 'hidden');
  }
  saveXlsx(path: string): void {
    this.m().saveToXlsx(path);
  }
  toBytes(): Uint8Array {
    return this.m().toBytes();
  }
  renameSheet(sheet: number, name: string): void {
    this.m().renameSheet(sheet, name);
  }
  patchStyle(sheet: number, row: number, col: number, p: EngineStylePatch): void {
    const m = this.m();
    const st = m.getCellStyle(sheet, row, col);
    const font = { ...st.font };
    if (p.bold !== undefined) font.b = p.bold;
    if (p.italic !== undefined) font.i = p.italic;
    if (p.underline !== undefined) font.u = p.underline;
    if (p.strike !== undefined) font.strike = p.strike;
    if (p.fontName !== undefined) font.name = p.fontName;
    if (p.fontSize !== undefined) font.sz = p.fontSize;
    if (p.fontColor !== undefined) {
      if (p.fontColor === null) delete font.color;
      else font.color = p.fontColor;
    }
    const fill = { ...st.fill };
    if (p.fill !== undefined) {
      if (p.fill === null) delete fill.color;
      else fill.color = p.fill;
    }
    const border = { ...st.border } as Record<string, unknown>;
    for (const side of ['top', 'right', 'bottom', 'left'] as const) {
      const b = p.border?.[side];
      if (b === undefined) continue;
      if (b === null) delete border[side];
      else border[side] = { style: b.style, color: b.color };
    }
    const alignment = { horizontal: 'general', vertical: 'bottom', wrap_text: false, ...(st.alignment ?? {}) } as NonNullable<typeof st.alignment>;
    let alignTouched = !!st.alignment;
    if (p.hAlign !== undefined) { alignment.horizontal = p.hAlign as typeof alignment.horizontal; alignTouched = true; }
    if (p.vAlign !== undefined) { alignment.vertical = p.vAlign as typeof alignment.vertical; alignTouched = true; }
    if (p.wrap !== undefined) { alignment.wrap_text = p.wrap; alignTouched = true; }
    const next = { ...st, font, fill, border: border as typeof st.border, num_fmt: p.numberFormat ?? st.num_fmt };
    if (alignTouched) next.alignment = alignment;
    m.setCellStyle(sheet, row, col, next);
  }
  setColumnWidth(sheet: number, col: number, widthChars: number): void {
    // IronCalc stores column widths in its own unit: 9 per Excel character (it writes width / 9).
    this.m().setColumnWidth(sheet, col, widthChars * 9);
  }
  setRowHeight(sheet: number, row: number, heightPt: number): void {
    // IronCalc row heights: it writes ht = height * 0.64 points.
    this.m().setRowHeight(sheet, row, heightPt / 0.64);
  }
  setFrozen(sheet: number, rows: number, cols: number): void {
    const m = this.m();
    m.setFrozenRowsCount(sheet, rows);
    m.setFrozenColumnsCount(sheet, cols);
  }
  setDefinedName(name: string, scope: number | null, formula: string): void {
    const m = this.m();
    const exists = m.getDefinedNameList().some((d) => d.name.toLowerCase() === name.toLowerCase() && (d.scope ?? null) === scope);
    if (exists) m.updateDefinedName(name, scope, name, scope, formula);
    else m.newDefinedName(name, scope, formula);
  }
  deleteDefinedName(name: string, scope: number | null): void {
    this.m().deleteDefinedName(name, scope);
  }
  close(): void {
    this.closed = true;
    // Drop the reference so the native model can be collected.
    (this as unknown as { model: IcModel | null }).model = null;
  }
}

export const ironCalcFactory: EngineFactory = {
  fromXlsx(path: string): Engine {
    return new IronCalcEngine(ironcalc().Model.fromXlsx(path, 'en', 'UTC', 'en'));
  },
  blank(): Engine {
    return new IronCalcEngine(new (ironcalc().Model)('workbook', 'en', 'UTC', 'en'));
  },
  fromBytes(bytes: Uint8Array): Engine {
    return new IronCalcEngine(ironcalc().Model.fromBytes(bytes, 'en'));
  },
};
