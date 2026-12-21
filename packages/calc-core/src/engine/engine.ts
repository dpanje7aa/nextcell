/**
 * Internal engine abstraction. Everything in calc-core talks to the
 * spreadsheet engine only through this interface so the engine can be swapped.
 * Sheets are 0-based indices, rows and columns are 1-based.
 */
export type EngineValueType = 'number' | 'string' | 'boolean' | 'error' | 'empty';

export interface EngineValue {
  type: EngineValueType;
  value: number | string | boolean | null;
}

export interface EngineDefinedName {
  name: string;
  scope: number | null;
  formula: string;
}

export interface Engine {
  readonly name: string;
  sheetNames(): string[];
  sheetIndex(name: string): number;
  getValue(sheet: number, row: number, col: number): EngineValue;
  /** Formula with leading "=", or null. */
  getFormula(sheet: number, row: number, col: number): string | null;
  getFormatted(sheet: number, row: number, col: number): string;
  /** Number-format code of the cell ("General", "0.00%", ...); optional. */
  getNumberFormat?(sheet: number, row: number, col: number): string | null;
  /** Change only the cell's number-format code; optional. */
  setNumberFormat?(sheet: number, row: number, col: number, code: string): void;
  /** Parses like a user typing: numbers, text, "=formula". */
  setInput(sheet: number, row: number, col: number, input: string): void;
  setNumber(sheet: number, row: number, col: number, value: number): void;
  setText(sheet: number, row: number, col: number, value: string): void;
  setBoolean(sheet: number, row: number, col: number, value: boolean): void;
  setFormula(sheet: number, row: number, col: number, formula: string): void;
  clear(sheet: number, row: number, col: number): void;
  evaluate(): void;
  /** [minRow, maxRow, minCol, maxCol]-style used area, or null when empty. */
  dimensions(sheet: number): { minRow: number; maxRow: number; minCol: number; maxCol: number } | null;
  allCells(): Array<[number, number, number]>;
  definedNames(): EngineDefinedName[];
  addSheet(name: string): number;
  deleteSheet(sheet: number): void;
  hideSheet(sheet: number): void;
  saveXlsx(path: string): void;
  close(): void;
  // ---- optional: editing, structure and serialisation (IronCalc implements all of them)
  /** Full engine state (sheets, cells, styles, names, layout), restorable with EngineFactory.fromBytes. */
  toBytes?(): Uint8Array;
  renameSheet?(sheet: number, name: string): void;
  /** Apply a style patch to one cell's engine-side style (what saveXlsx writes). */
  patchStyle?(sheet: number, row: number, col: number, patch: EngineStylePatch): void;
  /** Width in Excel character units (as written to <col width>). */
  setColumnWidth?(sheet: number, col: number, widthChars: number): void;
  /** Height in points. */
  setRowHeight?(sheet: number, row: number, heightPt: number): void;
  setFrozen?(sheet: number, rows: number, cols: number): void;
  /** Create or replace a defined name; formula without "=". */
  setDefinedName?(name: string, scope: number | null, formula: string): void;
  deleteDefinedName?(name: string, scope: number | null): void;
}

/** Engine-side style change; absent members are left as they are, null removes. */
export interface EngineStylePatch {
  numberFormat?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  fontName?: string;
  fontSize?: number;
  fontColor?: string | null;
  fill?: string | null;
  border?: { [side in 'top' | 'right' | 'bottom' | 'left']?: { style: string; color: string } | null };
  hAlign?: string;
  vAlign?: string;
  wrap?: boolean;
}

export interface EngineFactory {
  fromXlsx(path: string): Engine;
  blank(): Engine;
  /** Restore an engine from Engine.toBytes (optional). */
  fromBytes?(bytes: Uint8Array): Engine;
}
