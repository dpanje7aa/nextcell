# Contract changes

Log every change to packages/calc-core/src/contract.ts here, newest first.

## 2026-12-20 — calc-core: building, editing structure, saving (optional additions only)

New optional members (real core implements all; the fake core none):

- `CalcCore.newWorkbook?()` — an empty workbook with one sheet "Sheet1" (Calibri 11), loaded
  from a generated blank package so reader, style layer and engine agree. `Workbook.isNew` is
  true; `parityReport()` returns zero counts with `basis: 'new'` (nothing to check against).
  `ParityReport.basis?: 'file' | 'new'`.
- `Workbook.applyOps?(ops: WorkbookOp[], opts?: { returnUndo })` → `OpsResult` (`changed`,
  `written`, `structure`, `format`, `undo?`). Atomic: the engine state and host state are
  captured first and restored on any error ("Operation i of n (op): … Nothing was changed.").
  One recalculation per batch. Ops: addSheet, renameSheet (formulas and names follow),
  deleteSheet (refused while referenced by other sheets' formulas or names, or the last sheet),
  writeRange (text as typed, numbers/booleans exact, null clears), fillFormula (relative
  references shift as in Excel), clearRange, defineName / deleteName, formatRange (`StylePatch`
  + optional `outline`), setColumnWidths (characters), setRowHeights (points), mergeCells /
  unmergeCells (refused when a merge would hide content), freezePanes.
- `Workbook.snapshot?()` / `restoreSnapshot?(snap, { returnUndo })` / `clone?()` — whole-state
  snapshots (`WorkbookSnapshot`: engine bytes + host JSON) for undo, and an independent copy (the
  desktop's agent draft).
- `Workbook.savePreview?()` → `SavePreview { losses: SaveLoss[], macroEnabled, formulaCells }`:
  a trial save to a temporary file, read back with calc-core's own reader and reopened in the
  engine, compared with the workbook in memory (package features, unsupported sheets, defined
  names, values, formulas, cell formatting, sheet layout).
- `Workbook.verifySaved?(path)` → `SaveVerification` (cells/formulas/names compared,
  `mismatches`, `packageProblems`, `rewritten`).
- `saveAs(path)` now: refuses non-.xlsx targets and missing folders (IronCalc aborts the process
  otherwise), detaches the helper sheets, evaluates (IronCalc aborts when saving an unevaluated
  model), writes to a temporary file in the target folder, post-processes it (merges, original
  default row height/column width, cached values the engine cannot compute — UDFs and iterative
  cells — and `calcPr iterate`, fonts wrongly marked as theme fonts), verifies it strictly with the
  independent reader, and only then renames it over the target.

Left out, on purpose: inserting/deleting rows and columns (IronCalc 0.9.1 shifts cell formulas
but not defined names, so `=Rate*3` silently changes meaning) and reordering sheets (no engine
API). 

What a save keeps (measured on the fixtures): cell values, formulas (IronCalc rewrites them in
canonical form and drops redundant parentheses, e.g. `a+(b-c)` → `a+b-c`, reported as
"formulas-rewritten"), cached values, number formats, fonts, fills, borders, alignment, merges,
frozen panes, column widths, row heights, defined names (also constant ones), conditional formats
(the one rule in fcffsimpleginzu.xlsx survived). What it loses: charts, pictures, shapes,
comments/notes, data validation, Excel tables and their table styles (cells styled only by a
table style lose fill/bold/colour), print settings, rich text (saved as plain text), VBA, sheets
NextCell does not load (chart/dialog/macro sheets), pivot tables, sparklines, slicers, hyperlinks
and the rest of `FEATURES` in `src/xlsx/package.ts`. The preview lists exactly which of these a
given file has. How saved files look in Excel is not verified (no Excel available).

In-app styles: each cell's accumulated `StylePatch` is kept host-side (for display: reader base
style + patch, interned as new style ids reported through `RangeStyles.added`) and applied to the
engine's cell style (what is saved). Layout edits are kept host-side and in the engine, except
merges, which savepatch writes. After a save, reopening reads everything back from the file.

## 2026-12-20 — calc-core: workbook formatting (optional additions only)

New optional members, all filled by the real core (the fake core may omit them; the desktop
then renders plain cells):

- `Workbook.workbookStyles?(): WorkbookStyles` — the style table (`styles[id]: CellStyle`,
  id 0 = Normal), differential styles `dxfs` used by conditional formats, `defaultFont`,
  `maxDigitWidthPx`. Colours are concrete `#RRGGBB`: theme colours (with tint) and indexed
  colours are resolved; pattern and gradient fills are reduced to one colour (and reported).
- `Workbook.sheetLayout?(sheet): SheetLayout` — default and per-column widths / per-row heights
  in CSS px (Excel's conversion from the default font's max digit width), hidden rows and
  columns, merges (A1 ranges), frozen rows/columns, gridlines, tab colour.
- `Workbook.getStyles?(sheet, range): RangeStyles` — row-major style ids for the range (cell,
  row-default, column-default and table styles applied) plus `conditional`: the cells some
  conditional format applies to **now** (evaluated with current values; call again after an
  edit). At most 250,000 cells per call: fetch the visible window. `RangeStyles.added` lists
  styles created since `workbookStyles()` was read (a cell style combined with a table style);
  add them to the table you hold.
- `Workbook.formattingIssues?(): FormattingIssue[]` — what is not reproduced or was skipped:
  unsupported conditional-format rules (stdDev averages, non-standard icon sets, Excel 2010
  extension rules, rules over the formula-cell limit, rules whose formula uses a function the
  engine does not evaluate or is an error for every cell), table styles outside the built-in
  set NextCell draws, pattern/gradient fills, rotated text, drawings (charts, images,
  shapes) and legacy drawings (comments, form controls).
- `CellState.numberFormat?` is now always filled by `getCellState` (IronCalc spells General
  `"general"`); `restoreCellState` puts it back, so undoing "5%" typed into a General cell
  makes it General again. Treat it as opaque.
- `CellData.formatColor?: string` — the `#RRGGBB` text colour a number-format section gives
  this value (`[Red]` negatives, `[Color10]`); overrides the font colour when drawing.
- `ConditionalCellFormat.fill` (colour scale) is only present when no higher-priority rule's
  dxf sets a fill, so it can always be laid last.

Behaviour changes (no type change):
- Typing a value whose own format is in the same category as the cell's current number format
  (e.g. "1%" into a `0.00%` cell) keeps the cell's format; before, IronCalc replaced it with
  `0%`. Typing a different kind of value (a date into a percent cell) still takes the typed
  value's format, as Excel does.
- Conditional-format formula rules are evaluated by the same engine: on the first style call
  calc-core installs one formula per (rule, cell) on a hidden helper sheet
  `__calccore_cf` (like the UDF and iteration helpers), clipped to the populated extent of the
  sheet, then recalculates once. `getSheets()`, `setCell().changed`, parity and `saveAs` never
  show the helper sheet; `saveAs` writes the file without it. Cost measured on a synthetic
  50,000-row × 10-column sheet with five rules over 50,000 cells each: first style call 417 ms
  (31 ms without CF), each edit about 130 ms (40 ms without CF).

## 2026-12-20 — calc-core: review fixes (optional additions only)

New optional members (all filled by the real core; the fake core may omit them):

- `Workbook.getCellState?(sheet, ref): CellState` and
  `Workbook.restoreCellState?(sheet, ref, state): SetCellResult`. **Desktop: use these for
  undo/redo instead of `String(value)` through `setCell`**, which turned text "1,000",
  "00123", "TRUE", "=1+1" into numbers/booleans/formulas. Capture the state before the edit,
  restore it on undo; `restoreCellState` is atomic like `setCell` and returns the same
  `changed` list. `CellState` is `{kind:'empty'} | {kind:'formula', formula:'=…'} |
  {kind:'number'|'string'|'boolean'|'error', value}`; treat it as opaque. Fall back to the
  old path only when the methods are absent.
- `CellData.formatFallback?: true`: the cell's number format could not be rendered the way
  Excel would (East Asian numerals, non-Gregorian calendars, invalid code, negative or
  out-of-range date), so `formatted` is the General rendering. Desktop: optionally show a
  subtle marker; never re-format it yourself.
- `CellData.arrayRange?: string` (e.g. "B1:B3") on every cell of an array formula
  (Ctrl+Shift+Enter array or dynamic-array spill as saved). Only the top-left cell has
  `formula`. Desktop: make the other cells read-only and show "part of the array formula in
  B1"; `setCell` on them now throws a clear error (it used to corrupt state).
- `ParityReport.arrayCells?`, `nearMatchCount?`, `unsupportedSheets?`, `provenance?`;
  `ParityIssue.nearMatch?`, `ParityIssue.sheetNotLoaded?`;
  `Workbook.unsupportedSheets?(): UnsupportedSheet[]`; `Workbook.provenance?(): WorkbookProvenance`.
  Desktop:
  - `sheetNotLoaded: true` issues name a sheet (macro/dialog sheet) that is **not** in
    `getSheets()`; do not call `getCell`/navigate for them.
  - Show `unsupportedSheets` (kind `macrosheet` = Excel 4 macros, `dialogsheet`,
    `chartsheet`, with `formulaCount`) next to the VBA inventory as "not evaluated".
  - Show `provenance.caveats` (plain sentences) above the parity summary; say "values saved
    in the file", not "Excel's values", unless `provenance.savedByExcel` is true.
  - `nearMatch` issues are counted in `counts.mismatch`; label them "near-match" (detail
    has the difference).

Behaviour changes (no type change), all making the report stricter:
- Every cell of an array formula is compared and counted (was: top-left only), so
  `totalFormulaCells` grows and match percentages can go down. `dependents()` now follows
  array outputs (A2 → B1:B3 array → D2 = B2+B3).
- Match tolerance is relative 1e-12 (absolute 1e-14 near zero), was 1e-9 / 1e-12.
- Formulas on Excel 4 macro / dialog sheets, formulas that reference those sheets, and
  shared-formula cells whose master is missing are `unsupported-fn` issues (were dropped).
- `setCell` throws on a non-top-left array cell, or a value into a multi-cell array's top-left
  cell; on any throw nothing changed.
- `CellData.formatted` comes from an Excel-compatible formatter (numfmt): 0.125 with "0%" is
  "13%", 1.005 with "0.00" is "1.01", "# ?/?" fractions, 1904 dates. General uses Excel's
  default column width rendering (12+ character numbers are rounded or shown in E notation).
- `exportPython()`: array formula cells, formulas reading where a dynamic array can spill,
  and circular references without iterative calculation raise `Unsupported` (were stale
  constants or a guessed 0).

## 2026-12-20 — calc-core: range-based dependency graph (no type change)

Runtime notes only; `contract.ts` is unchanged and no caps were added.
- `precedents()` / `dependents()` return the same cells as before. A depth-1 `precedents()` of a
  cell that reads whole columns returns every populated cell in them (e.g. 100,001 cells for
  `SUMIFS(D:D,B:B,A1)` over 50,000 rows, ~90 ms); callers that display the list should limit it.
- A UDF range argument that runs past the sheet's used range (`A:A`, `3:3`, `A1:Z1048576`) is
  clipped to the used range (at least one row/column is kept), so the `CellValue[][]` it receives
  can have fewer rows/columns than the reference spans. Previously it was materialised in full.
- `exportPython()` lists `INPUTS` in sheet/row/column order (was first-use order); values unchanged.

## 2026-12-20 — calc-core: `ParityReport.rootCauses?: CellAddress[]` (optional, additive)

`parityReport()` now also returns the distinct root-cause cells of all mismatches.
A mismatch whose `rootCause` is absent is itself a root cause. Nothing else in the
contract changed.

Runtime notes (no type change):
- `precedents()` / `dependents()` default `depth` is unlimited (full transitive closure);
  pass `1` for direct only. `dependents()` conservatively includes every OFFSET/INDIRECT cell.
- `SheetInfo.rowCount` / `columnCount` are the last used row / column (grid extent from A1).
- A UDF registered with `registerUdf` receives a scalar for single-cell arguments and a
  row-major `CellValue[][]` for multi-cell range arguments (typed as `CellValue` in the contract).
- `parityReport()` always verifies the workbook as loaded from disk; after `setCell` edits it
  re-verifies on a fresh copy of the file (with the registered UDFs).

Large workbooks (optional additions; existing callers are unaffected):
- `CalcCore.loadWorkbook(path, opts?)` takes `LoadOptions.onProgress`, called before each of
  four steps (`unzip`, `read`, `engine`, `calculate`); the load yields to the event loop after
  each call so the report can be delivered from a busy process.
- `CalcCore.previewWorkbook?(path)` returns a read-only `Workbook` (`preview: true`) served from
  the values and formatting saved in the file, without the calculation engine. Reads and style
  methods work; everything else throws. Formula-based conditional formats are not evaluated.
- `CalcCore.estimateLoad?(path)` returns `LoadEstimate`: sizes from the zip directory and a rough
  heap estimate (about 11 MB of heap per MB of sheet XML for the full workbook, 3.5 MB for the
  preview, measured on synthetic models with `scripts/profile-load.ts`).

Runtime notes (no type change):
- Sheets are read by a byte scanner (`readSheetBytes` in `xlsx/reader.ts`) instead of the XML
  tree parser; anything outside the plain form Excel writes falls back to the tree parser.
  `test/reader-fast.test.ts` holds the two to identical output on every fixture.
- `FormulaInfo` records kept by the dependency graph are read-only and no longer carry `ast`;
  their `functions` sets are shared between formulas.
