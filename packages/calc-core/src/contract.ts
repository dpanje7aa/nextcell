/**
 * Shared contract between the calculation core (packages/calc-core) and the
 * desktop app (apps/desktop). Both sides build against this file. Change it
 * only by adding optional members, and note the change in CONTRACT-CHANGES.md
 * at the repo root so the other side sees it.
 *
 * Cell references are A1-style without sheet name ("B7"); ranges are "A1:D20".
 */
export type CellValue = number | string | boolean | null;
export type CellType = 'number' | 'string' | 'boolean' | 'error' | 'empty';

export interface CellData {
  ref: string;
  type: CellType;
  /** Computed value; for errors, the Excel error code such as "#DIV/0!". */
  value: CellValue;
  /** Formula text including the leading "=", when the cell holds a formula. */
  formula?: string;
  /** Value rendered with the cell's number format. */
  formatted: string;
  /**
   * Optional (calc-core): true when the cell's number format could not be rendered the
   * way Excel renders it, so `formatted` holds the value in General format instead.
   */
  formatFallback?: boolean;
  /**
   * Optional (calc-core): "#RRGGBB" text colour that the cell's number format gives this value
   * (e.g. "[Red]" in "#,##0;[Red]-#,##0" for a negative number). It overrides the font colour.
   */
  formatColor?: string;
  /**
   * Optional (calc-core): for every cell inside an array formula (legacy Ctrl+Shift+Enter
   * array or dynamic-array spill, as recorded in the file), the array's range, e.g.
   * "B1:B3". Only the top-left cell carries `formula`; the other cells cannot be edited
   * on their own (setCell throws).
   */
  arrayRange?: string;
}

export interface SheetInfo {
  name: string;
  index: number;
  /** Used range, e.g. "A1:H42"; null when the sheet is empty. */
  usedRange: string | null;
  rowCount: number;
  columnCount: number;
  formulaCount: number;
}

export interface CellAddress {
  sheet: string;
  ref: string;
}

export interface DefinedName {
  name: string;
  /** e.g. "Holdings!$A$2:$D$40" */
  refersTo: string;
  scope: string | null;
}

export type ParityStatus =
  | 'match'
  | 'mismatch'
  | 'no-cache'
  | 'volatile'
  | 'unsupported-fn'
  | 'external-link';

export interface ParityIssue extends CellAddress {
  status: Exclude<ParityStatus, 'match'>;
  formula: string;
  cached: CellValue;
  computed: CellValue;
  /** For mismatches caused upstream: the earliest mismatching precedent. */
  rootCause?: CellAddress;
  detail?: string;
  /**
   * Optional (calc-core): a numeric mismatch that is within the old, looser tolerance
   * (relative 1e-9) but not the current one (relative 1e-12). Still counted as mismatch.
   */
  nearMatch?: boolean;
  /**
   * Optional (calc-core): the issue is on a sheet the engine does not load (Excel 4 macro
   * sheet, dialog sheet). `sheet` is then not in getSheets() and getCell() on it throws.
   */
  sheetNotLoaded?: boolean;
}

/** Optional (calc-core): sheets in the file that are not loaded into the engine. */
export interface UnsupportedSheet {
  name: string;
  kind: 'macrosheet' | 'dialogsheet' | 'chartsheet';
  state: 'visible' | 'hidden' | 'veryHidden';
  /** Formula cells on the sheet (Excel 4 macro formulas for macro sheets); never evaluated. */
  formulaCount: number;
  /** Non-empty cells on the sheet. */
  cellCount: number;
}

/** Optional (calc-core): where the values saved in the file come from. */
export interface WorkbookProvenance {
  /** docProps/app.xml Application, e.g. "Microsoft Excel"; null when absent. */
  application: string | null;
  /** docProps/app.xml AppVersion, e.g. "16.0300"; null when absent. */
  appVersion: string | null;
  /** workbook.xml fileVersion appName ("xl" when Excel saved the file); null when absent. */
  fileVersionAppName: string | null;
  /**
   * True only when every marker in the file says Excel saved it (Application is Microsoft
   * Excel and fileVersion appName is "xl"). False when unknown. Other tools can write
   * these markers too, so true is evidence, not proof.
   */
  savedByExcel: boolean;
  /** calcPr fullCalcOnLoad: the file asks for a full recalculation on open (saved values may be stale). */
  fullCalcOnLoad: boolean;
  /** calcPr calcId (calculation engine version that last computed the file); null when absent. */
  calcId: string | null;
  /** Plain-language caveats about the values saved in the file; empty when there are none. */
  caveats: string[];
}

/**
 * Optional (calc-core): exact content of a cell, for undo. Literals keep their type, so
 * text "00123", "1,000", "TRUE" or "=1+1" stays text.
 */
export type CellState = (
  | { kind: 'empty' }
  /** Formula with leading "=", exactly as stored (may contain _xlfn. prefixes). */
  | { kind: 'formula'; formula: string }
  | { kind: 'number'; value: number }
  | { kind: 'string'; value: string }
  | { kind: 'boolean'; value: boolean }
  /** An error constant typed into the cell, e.g. "#N/A". */
  | { kind: 'error'; value: string }
) & {
  /**
   * Optional (calc-core): the cell's number-format code when it was captured. restoreCellState
   * puts it back, so undoing an edit that changed the format (typing "1%" into a General cell)
   * restores it too.
   */
  numberFormat?: string;
};

// ---------------------------------------------------------------- visual formatting (optional, calc-core)
/** Colours are concrete "#RRGGBB" (theme colours with tint and indexed colours are already resolved). */
export type BorderLineStyle =
  | 'thin' | 'medium' | 'thick' | 'double' | 'hair' | 'dotted' | 'dashed' | 'dashDot' | 'dashDotDot'
  | 'mediumDashed' | 'mediumDashDot' | 'mediumDashDotDot' | 'slantDashDot';

export interface BorderSide {
  style: BorderLineStyle;
  color: string;
}

export interface FontStyle {
  name?: string;
  /** Points. */
  size?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: 'single' | 'double' | 'singleAccounting' | 'doubleAccounting';
  strike?: boolean;
  color?: string;
}

/**
 * Optional (calc-core): visual style of a cell. Absent members mean "not set" (the default:
 * no fill, the workbook's default font, no border, general alignment).
 * Gradient and pattern fills are reduced to their primary colour; text rotation is ignored.
 */
export interface CellStyle {
  fill?: string;
  font?: FontStyle;
  border?: { top?: BorderSide; right?: BorderSide; bottom?: BorderSide; left?: BorderSide };
  hAlign?: 'general' | 'left' | 'center' | 'right' | 'fill' | 'justify' | 'centerContinuous' | 'distributed';
  vAlign?: 'top' | 'center' | 'bottom' | 'justify' | 'distributed';
  wrap?: boolean;
  /** Indent level (Excel: about 3 characters of the default font per level). */
  indent?: number;
  shrinkToFit?: boolean;
}

/** Optional (calc-core): the workbook's style table. Cells refer to it by id (see RangeStyles). */
export interface WorkbookStyles {
  /** Style id → style. Id 0 is the workbook's default (Normal) cell style. */
  styles: CellStyle[];
  /** Differential styles used by conditional formatting (by dxf id); only the members a rule sets. */
  dxfs: CellStyle[];
  /** Font of the Normal style, the basis of column widths. */
  defaultFont: { name: string; size: number; color: string };
  /** Maximum digit width of the default font in pixels (Excel's column-width unit). */
  maxDigitWidthPx: number;
}

/** Optional (calc-core): sheet geometry and view settings. Rows and columns are 1-based. */
export interface SheetLayout {
  sheet: string;
  defaultColWidthPx: number;
  defaultRowHeightPx: number;
  /** [firstCol, lastCol, widthPx] for columns with their own width. */
  colWidths: Array<[number, number, number]>;
  /** [row, heightPx] for rows with their own height. */
  rowHeights: Array<[number, number]>;
  /** [firstCol, lastCol] ranges of hidden columns. */
  hiddenCols: Array<[number, number]>;
  hiddenRows: number[];
  /** Merged ranges, e.g. "A1:C2". The top-left cell holds the value and style. */
  merges: string[];
  frozenRows: number;
  frozenCols: number;
  showGridLines: boolean;
  tabColor: string | null;
}

export type IconSetName =
  | '3Arrows' | '3ArrowsGray' | '3Flags' | '3TrafficLights1' | '3TrafficLights2' | '3Signs' | '3Symbols' | '3Symbols2'
  | '4Arrows' | '4ArrowsGray' | '4RedToBlack' | '4Rating' | '4TrafficLights'
  | '5Arrows' | '5ArrowsGray' | '5Rating' | '5Quarters';

/** Conditional formatting that applies to one cell, evaluated with the current values. */
export interface ConditionalCellFormat {
  ref: string;
  /** Differential styles (WorkbookStyles.dxfs ids) to lay over the cell's style, in order (later wins). */
  dxfs?: number[];
  /**
   * Colour-scale fill; applied after `dxfs`. Only present when no higher-priority rule's dxf sets
   * a fill, so laying it last is always right.
   */
  fill?: string;
  /** Data bar: `fraction` of the cell width (0..1) filled with `color` from the left. */
  dataBar?: { fraction: number; color: string; gradient: boolean; showValue: boolean };
  /** Icon `index` (0 = lowest band) of a standard icon set. */
  icon?: { set: IconSetName; index: number; showValue: boolean };
}

/** Optional (calc-core): style ids and conditional formats for a range. */
export interface RangeStyles {
  range: string;
  /** Row-major WorkbookStyles.styles ids covering the range (row, column and table styles applied). */
  ids: number[][];
  /** Only cells that some conditional format currently applies to. */
  conditional: ConditionalCellFormat[];
  /**
   * Styles created since the style table was last fetched (a cell's own style combined with a
   * table style, made on first use), as [id, style]. Add them to the WorkbookStyles.styles you hold.
   */
  added?: Array<[number, CellStyle]>;
}

/** Optional (calc-core): formatting NextCell could not reproduce. */
export interface FormattingIssue {
  sheet: string;
  /** The range the rule or style applies to. */
  range: string;
  /** e.g. "conditional format: timePeriod", "table style TableStyleLight8". */
  what: string;
  reason: string;
}

export interface ParityReport {
  totalFormulaCells: number;
  counts: Record<ParityStatus, number>;
  /** Every formula cell whose status is not "match". */
  issues: ParityIssue[];
  unsupportedFunctions: string[];
  /**
   * Distinct root-cause cells of all mismatches: mismatching cells that have no
   * non-matching precedent of their own (or the upstream unsupported/external
   * cell that caused them). Added by calc-core; optional.
   */
  rootCauses?: CellAddress[];
  /**
   * Optional (calc-core): number of mismatches that are near-matches (see
   * ParityIssue.nearMatch). Included in counts.mismatch.
   */
  nearMatchCount?: number;
  /**
   * Optional (calc-core): cells of array formulas (top-left cells and the rest of each
   * array range) included in totalFormulaCells. Every one is compared individually.
   */
  arrayCells?: number;
  /** Optional (calc-core): sheets not loaded into the engine; their formulas are issues. */
  unsupportedSheets?: UnsupportedSheet[];
  /** Optional (calc-core): provenance of the values saved in the file, with caveats. */
  provenance?: WorkbookProvenance;
  /**
   * Optional (calc-core): "new" for a workbook created in the app that was never saved: there are
   * no saved values to check against, and the counts are all zero. Absent means "file".
   */
  basis?: 'file' | 'new';
}

// ---------------------------------------------------------------- building and saving (optional, calc-core)
/**
 * Optional (calc-core): a formatting change for every cell of a range. Absent members are left
 * as they are; null removes (no fill, automatic font colour, no border on that side).
 * Colours are "#RRGGBB". Border styles the engine can write: thin, medium, thick, double, dotted,
 * mediumDashed, mediumDashDot, mediumDashDotDot, slantDashDot.
 */
export interface StylePatch {
  /** Excel number-format code, e.g. "#,##0.00", "0.0%", "$#,##0;[Red]-$#,##0", "yyyy-mm-dd". */
  numberFormat?: string;
  font?: { name?: string; size?: number; bold?: boolean; italic?: boolean; underline?: boolean; strike?: boolean; color?: string | null };
  fill?: string | null;
  /** Applied to every cell of the range (use WorkbookOp formatRange.outline for a box around it). */
  border?: { top?: BorderSide | null; right?: BorderSide | null; bottom?: BorderSide | null; left?: BorderSide | null };
  hAlign?: 'general' | 'left' | 'center' | 'right' | 'fill' | 'justify' | 'centerContinuous' | 'distributed';
  vAlign?: 'top' | 'center' | 'bottom' | 'justify' | 'distributed';
  wrap?: boolean;
}

/**
 * Optional (calc-core): one editing operation for Workbook.applyOps. Sheet names are matched
 * case-insensitively. Inserting/deleting rows or columns and reordering sheets are not offered
 * (see CONTRACT-CHANGES.md: the engine does not do them reliably).
 */
export type WorkbookOp =
  /** Append a new, empty sheet. */
  | { op: 'addSheet'; name: string }
  /** Formulas and defined names that refer to the sheet follow the new name. */
  | { op: 'renameSheet'; sheet: string; name: string }
  /** Refused while a formula on another sheet or a defined name refers to the sheet, or for the last sheet. */
  | { op: 'deleteSheet'; sheet: string }
  /**
   * Row-major inputs covering `range` exactly. Text is taken as a user would type it ("42",
   * "5%", "=B2*C2"; "" clears the cell); numbers and booleans are stored exactly; null clears.
   */
  | { op: 'writeRange'; sheet: string; range: string; inputs: Array<Array<string | number | boolean | null>> }
  /** Write `formula` (with "=") into the top-left cell and fill it across the range; relative references shift as in Excel. */
  | { op: 'fillFormula'; sheet: string; range: string; formula: string }
  /** Clear values and formulas (formatting stays). */
  | { op: 'clearRange'; sheet: string; range: string }
  /** Create or replace a defined name; refersTo like "Inputs!$B$2" or "=Inputs!$B$2:$B$9". scope: a sheet name for a local name. */
  | { op: 'defineName'; name: string; refersTo: string; scope?: string | null }
  | { op: 'deleteName'; name: string; scope?: string | null }
  | { op: 'formatRange'; sheet: string; range: string; style: StylePatch; outline?: BorderSide | null }
  /** columns: "B" or "B:D"; width in Excel character units (8.43 is Excel's default). */
  | { op: 'setColumnWidths'; sheet: string; columns: string; width: number }
  /** rows: "3" or "3:5"; height in points (15 is Excel's default for Calibri 11). */
  | { op: 'setRowHeights'; sheet: string; rows: string; height: number }
  /** Refused when a cell other than the top-left one has content, or the range overlaps another merge. */
  | { op: 'mergeCells'; sheet: string; range: string }
  /** Removes every merge inside the range. */
  | { op: 'unmergeCells'; sheet: string; range: string }
  | { op: 'freezePanes'; sheet: string; rows: number; columns: number };

/** Optional (calc-core): result of Workbook.applyOps. */
export interface OpsResult extends SetCellResult {
  /** Cells whose content was written (values, formulas or cleared), in operation order. */
  written: CellAddress[];
  /** Sheets or defined names changed: re-read getSheets() and definedNames(). */
  structure: boolean;
  /** Formatting or layout changed: re-read workbookStyles(), sheetLayout() and getStyles(). */
  format: boolean;
  /** With opts.returnUndo: the state before the call (pass to restoreSnapshot to undo it). */
  undo?: WorkbookSnapshot;
}

/**
 * Optional (calc-core): the whole state of a workbook (engine model plus NextCell's own layer:
 * formulas, names, in-app formatting, merges). Opaque; structured-clone safe.
 */
export interface WorkbookSnapshot {
  readonly engine: Uint8Array;
  readonly host: string;
}

/** Optional (calc-core): something in the file that saving would drop or change. */
export interface SaveLoss {
  /** Stable kind, e.g. "charts", "conditional-formats", "cell-formatting", "values". */
  kind: string;
  /** Plain-language description for the user, with counts, e.g. "2 charts on sheet \"Summary\"". */
  what: string;
  count: number;
  /** Up to a few example locations ("Sheet!A1" or sheet names). */
  examples?: string[];
}

/** Optional (calc-core): what a save would write, found by saving to a temporary file and reading it back. */
export interface SavePreview {
  /** Empty when the saved file keeps everything NextCell knows about. */
  losses: SaveLoss[];
  /** The source is macro-enabled (.xlsm or has a VBA project); saving always writes a macro-free .xlsx. */
  macroEnabled: boolean;
  /** Formula cells compared between the current state and the file read back; all matched when losses has no "values" entry. */
  formulaCells: number;
}

/** Optional (calc-core): independent check of a written file (calc-core's own zip/XML reader, not the engine). */
export interface SaveVerification {
  path: string;
  /** Non-empty cells compared (cached value and formula) against the workbook in memory. */
  cellsCompared: number;
  formulaCells: number;
  /** Differences (empty when the file matches); each "Sheet!A1: ...". */
  mismatches: string[];
  /** Package checks: XML parts parse, content types and relationships resolve. */
  packageProblems: string[];
  /**
   * Formulas the engine wrote with redundant parentheses dropped (a+(b-c) as a+b-c): the same
   * result in exact arithmetic, so not counted as mismatches. "Sheet!A1: =old → =new".
   */
  rewritten?: string[];
}

export type VbaProcedureClass = 'udf' | 'action' | 'external';

export interface VbaProcedure {
  name: string;
  kind: 'function' | 'sub';
  classification: VbaProcedureClass;
  /** Why it was classified this way, e.g. "calls CreateObject". */
  reasons: string[];
  /** Cells whose formulas call this function, for UDFs. */
  usedIn: CellAddress[];
}

export interface VbaModule {
  name: string;
  kind: 'standard' | 'class' | 'sheet' | 'workbook' | 'form';
  source: string;
  procedures: VbaProcedure[];
}

export interface SetCellResult {
  /** Every cell whose computed value changed, including the edited one. */
  changed: CellAddress[];
}

/** JS reimplementation of a VBA custom function, supplied by the host. */
export type UdfImplementation = (...args: CellValue[]) => CellValue;

export interface Workbook {
  readonly id: string;
  readonly path: string;
  /** Optional (calc-core): true for the read-only view from CalcCore.previewWorkbook. */
  readonly preview?: boolean;
  getSheets(): SheetInfo[];
  getCell(sheet: string, ref: string): CellData;
  /** Row-major grid covering the range. */
  getCells(sheet: string, range: string): CellData[][];
  /** Input is what a user would type: "42", "text", or "=SUM(A1:A3)". */
  setCell(sheet: string, ref: string, input: string): SetCellResult;
  recalc(): void;
  precedents(sheet: string, ref: string, depth?: number): CellAddress[];
  dependents(sheet: string, ref: string, depth?: number): CellAddress[];
  definedNames(): DefinedName[];
  parityReport(): ParityReport;
  vbaInventory(): VbaModule[];
  registerUdf(name: string, impl: UdfImplementation): void;
  exportPython(): string;
  saveAs(path: string): void;
  close(): void;
  /** Optional (calc-core): exact current content of a cell, for undo. */
  getCellState?(sheet: string, ref: string): CellState;
  /**
   * Optional (calc-core): put back a state captured with getCellState. Atomic like setCell
   * (on error nothing changes) and returns the same `changed` list.
   */
  restoreCellState?(sheet: string, ref: string, state: CellState): SetCellResult;
  /** Optional (calc-core): sheets in the file that are not loaded (macro, dialog, chart sheets). */
  unsupportedSheets?(): UnsupportedSheet[];
  /** Optional (calc-core): where the values saved in the file come from. */
  provenance?(): WorkbookProvenance;
  /** Optional (calc-core): the style table (fetch once per workbook). */
  workbookStyles?(): WorkbookStyles;
  /** Optional (calc-core): column widths, row heights, merges, frozen panes, gridlines, tab colour. */
  sheetLayout?(sheet: string): SheetLayout;
  /**
   * Optional (calc-core): style ids and live conditional formats for a range (fetch the visible
   * range). Conditional formats are re-evaluated after edits.
   */
  getStyles?(sheet: string, range: string): RangeStyles;
  /** Optional (calc-core): conditional-format rules and styles that are not reproduced. */
  formattingIssues?(): FormattingIssue[];
  /**
   * Optional (calc-core): apply editing operations in order, atomically (if one fails, nothing
   * changed and the error names the failing operation). One recalculation for the whole batch.
   */
  applyOps?(ops: WorkbookOp[], opts?: { returnUndo?: boolean }): OpsResult;
  /** Optional (calc-core): capture the whole state (for undo of applyOps). */
  snapshot?(): WorkbookSnapshot;
  /**
   * Optional (calc-core): put back a snapshot of this workbook. `changed` lists cells whose value
   * changed; with opts.returnUndo, `undo` is the state before (for redo).
   */
  restoreSnapshot?(snap: WorkbookSnapshot, opts?: { returnUndo?: boolean }): OpsResult;
  /** Optional (calc-core): an independent copy (own engine) with the same state, e.g. for a draft. */
  clone?(): Workbook;
  /** Optional (calc-core): true for a workbook created with CalcCore.newWorkbook that has no file of its own yet. */
  readonly isNew?: boolean;
  /** Optional (calc-core): what saving would drop or change for this workbook (trial save + read back). */
  savePreview?(): SavePreview;
  /** Optional (calc-core): check a written .xlsx with calc-core's own reader against the workbook in memory. */
  verifySaved?(path: string): SaveVerification;
}

/** Optional (calc-core): a step of loadWorkbook, reported before the step starts. */
export interface LoadProgress {
  /**
   * unzip: decompressing the file; read: reading sheets (values, formulas, formatting);
   * engine: the calculation engine parsing the file; calculate: analysing formulas and the
   * first full recalculation.
   */
  phase: 'unzip' | 'read' | 'engine' | 'calculate';
  /** 1-based step number and the number of steps. */
  step: number;
  steps: number;
}

export interface LoadOptions {
  /** Called before each step; loadWorkbook yields to the event loop after calling it. */
  onProgress?: (p: LoadProgress) => void;
}

/** Optional (calc-core): sizes from the zip directory of a workbook file, and what loading it should need. */
export interface LoadEstimate {
  fileBytes: number;
  uncompressedBytes: number;
  /** Uncompressed size of the sheet XML parts: what load time and memory scale with. */
  sheetXmlBytes: number;
  sheetParts: number;
  /** Rough number of stored cells. */
  estimatedCells: number;
  /** Rough JavaScript heap the full workbook needs, in MB (upper end; formula-dense sheets). */
  estimatedHeapMB: number;
  /** Rough heap the read-only preview needs, in MB. */
  estimatedPreviewHeapMB: number;
}

export interface CalcCore {
  loadWorkbook(path: string, opts?: LoadOptions): Promise<Workbook>;
  /**
   * Optional (calc-core): a read-only view of the file as saved (Workbook.preview is true):
   * getSheets, getCell(s), definedNames, workbookStyles, sheetLayout and getStyles answer from the
   * file's saved values and formatting, without the calculation engine; every other method throws.
   * Ready several times sooner and in about a third of the memory of loadWorkbook. Conditional
   * formats that depend on a formula are not shown.
   */
  previewWorkbook?(path: string): Promise<Workbook>;
  /** Optional (calc-core): sizes and a memory estimate without decompressing or parsing anything. */
  estimateLoad?(path: string): LoadEstimate;
  /**
   * Optional (calc-core): a new workbook with one empty sheet ("Sheet1"), Calibri 11. It has no
   * saved values, so its parity report has basis "new" and counts nothing.
   */
  newWorkbook?(): Promise<Workbook>;
}
