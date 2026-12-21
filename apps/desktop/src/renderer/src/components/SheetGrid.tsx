/**
 * AG Grid (Community) view over a workbook range. Community has no range
 * selection, so reference outlines are drawn per cell from the store's
 * highlights (inset box-shadows on the range edges plus a tint).
 */
import { useEffect, useMemo, useRef } from 'react';
import { AgGridReact } from 'ag-grid-react';
import {
  AllCommunityModule,
  ModuleRegistry,
  themeQuartz,
  type CellClassParams,
  type CellClickedEvent,
  type ColDef,
  type GridApi,
  type GridReadyEvent,
  type NewValueParams,
} from 'ag-grid-community';
import type { CellData, ConditionalCellFormat, WorkbookStyles } from '@shared/ipc';
import { effectiveStyle, textAlign } from '../lib/cellStyle';
import { cellToRef, indexToCol, parseRange, type RangePos } from '@shared/a1';
import { getState, selectCell, setState, useStore, type Highlight } from '../store';

ModuleRegistry.registerModules([AllCommunityModule]);

export const gridTheme = themeQuartz.withParams({
  backgroundColor: 'var(--surface)',
  foregroundColor: 'var(--text)',
  headerBackgroundColor: 'var(--surface-2)',
  headerTextColor: 'var(--muted)',
  borderColor: 'var(--border)',
  rowBorder: { color: 'var(--border)' },
  columnBorder: { color: 'var(--border)' },
  accentColor: 'var(--accent)',
  fontFamily: 'var(--font)',
  fontSize: 12,
  headerFontSize: 11,
  headerFontWeight: 600,
  rowHeight: 28,
  headerHeight: 28,
  spacing: 5,
  wrapperBorder: false,
  wrapperBorderRadius: 0,
  oddRowBackgroundColor: 'var(--surface)',
  rowHoverColor: 'var(--accent-soft)',
  selectedRowBackgroundColor: 'transparent',
  cellHorizontalPadding: 10,
});

/** Tables in workbook style: the source cells' colours on a light surface (in both app themes). */
export const tableWbTheme = themeQuartz.withParams({
  backgroundColor: '#FFFFFF',
  foregroundColor: '#1F1F1F',
  headerBackgroundColor: '#F3F4F6',
  headerTextColor: '#4B5563',
  borderColor: '#E5E7EB',
  rowBorder: { color: '#E5E7EB' },
  columnBorder: { color: '#E5E7EB' },
  accentColor: '#2563eb',
  fontFamily: 'var(--font)',
  fontSize: 12,
  headerFontSize: 11,
  headerFontWeight: 600,
  rowHeight: 28,
  headerHeight: 28,
  spacing: 5,
  wrapperBorder: false,
  wrapperBorderRadius: 0,
  oddRowBackgroundColor: '#FFFFFF',
  rowHoverColor: 'rgba(37, 99, 235, 0.06)',
  selectedRowBackgroundColor: 'transparent',
  cellHorizontalPadding: 10,
});

/** Source formatting for a table: style ids and live conditional formats of the bound range. */
export interface TableWorkbookStyle {
  table: WorkbookStyles;
  ids: number[][];
  conditional: Map<string, ConditionalCellFormat>;
}

const REF_COLORS = ['--s1', '--s2', '--s3', '--s4', '--s5', '--s6', '--s7', '--s8'];

interface Row {
  __row: number;
  [col: string]: CellData | number;
}

interface Ctx {
  sheet: string;
  highlights: { color: number; r: RangePos }[];
  selected: string | null;
}

export interface SheetGridProps {
  sheet: string;
  range: string;
  cells: CellData[][];
  mode: 'sheet' | 'table';
  headerRow?: boolean;
  editableColumns?: string[];
  totalsRow?: boolean;
  showFormulas?: boolean;
  testId?: string;
  /** Draw the source cells' fills, font colours, bold/italic and alignment. */
  workbookStyle?: TableWorkbookStyle | null;
}

function cellOf(p: { data?: Row; colDef: ColDef }): CellData | undefined {
  const key = (p.colDef as ColDef & { cellKey?: string }).cellKey ?? '';
  return p.data?.[key] as CellData | undefined;
}

export function SheetGrid(props: SheetGridProps) {
  const { sheet, range, cells, mode } = props;
  const apiRef = useRef<GridApi | null>(null);
  const highlights = useStore((s) => s.highlights);
  const selection = useStore((s) => s.selection);
  const reveal = useStore((s) => s.reveal);
  const r = useMemo(() => parseRange(range)!, [range]);
  const headerRow = mode === 'table' && props.headerRow !== false;
  const bodyCells = headerRow ? cells.slice(1) : cells;
  const bodyStartRow = r.start.row + (headerRow ? 1 : 0);

  const ctx: Ctx = useMemo(
    () => ({
      sheet,
      highlights: highlights
        .filter((h: Highlight) => h.sheet.toLowerCase() === sheet.toLowerCase())
        .map((h) => ({ color: h.color, r: parseRange(h.range)! }))
        .filter((h) => h.r),
      selected: selection && selection.sheet === sheet ? selection.ref : null,
    }),
    [highlights, selection, sheet],
  );
  const ctxRef = useRef(ctx);
  ctxRef.current = ctx;
  const wbRef = useRef(props.workbookStyle ?? null);
  wbRef.current = props.workbookStyle ?? null;

  const colDefs = useMemo<ColDef[]>(() => {
    const defs: ColDef[] = [];
    if (mode === 'sheet')
      defs.push({
        headerName: '',
        colId: '__rownum',
        valueGetter: (p) => (p.data ? (p.data as Row).__row + 1 : ''),
        width: 46,
        pinned: 'left',
        cellClass: 'rownum',
        sortable: false,
        resizable: false,
        suppressMovable: true,
      });
    const nCols = r.end.col - r.start.col + 1;
    for (let i = 0; i < nCols; i++) {
      const absCol = r.start.col + i;
      const letter = indexToCol(absCol);
      const header = headerRow ? (cells[0]?.[i]?.formatted ?? letter) : letter;
      const editable = mode === 'table' && (props.editableColumns ?? []).map((c) => c.toUpperCase()).includes(letter);
      const sample = bodyCells.slice(0, 20).map((row) => row[i]);
      const numeric = sample.filter((c) => c && c.type === 'number').length >= Math.max(1, sample.filter((c) => c && c.type !== 'empty').length / 2);
      const wbs = props.workbookStyle;
      const headStyle = wbs && headerRow ? effectiveStyle(wbs.table, wbs.ids[0]?.[i], wbs.conditional.get(cells[0]?.[i]?.ref ?? '')) : null;
      const def: ColDef & { cellKey: string } = {
        headerStyle: headStyle
          ? {
              backgroundColor: headStyle.fill ?? '',
              color: headStyle.font?.color ?? '',
              fontWeight: headStyle.font?.bold ? '700' : '',
              fontStyle: headStyle.font?.italic ? 'italic' : '',
            }
          : undefined,
        colId: letter,
        cellKey: `c${i}`,
        headerName: header,
        headerClass: mode === 'sheet' ? 'colhdr' : numeric ? 'ag-right-aligned-header' : undefined,
        // Tables: wide enough for the longest value shown (accounting formats are wide); the grid scrolls sideways if needed.
        minWidth: mode === 'table' ? Math.min(260, Math.max(60, 28 + 7.4 * Math.max(String(header).length, ...cells.slice(0, 60).map((row) => (row[i]?.formatted ?? '').trim().length)))) : 60,
        width: mode === 'sheet' ? (i === 0 ? 150 : 110) : undefined,
        flex: mode === 'table' ? (numeric ? 1 : 1.3) : undefined,
        sortable: mode === 'table',
        suppressMovable: true,
        editable: editable ? (p) => !cellOf(p as never)?.formula : false,
        valueGetter: (p) => {
          const c = cellOf(p as never);
          if (!c) return '';
          return props.showFormulas && c.formula ? c.formula : c.formatted;
        },
        comparator: (_a, _b, na, nb) => {
          const ca = (na.data as Row)?.[`c${i}`] as CellData | undefined;
          const cb = (nb.data as Row)?.[`c${i}`] as CellData | undefined;
          const va = ca?.value;
          const vb = cb?.value;
          if (typeof va === 'number' && typeof vb === 'number') return va - vb;
          return String(va ?? '').localeCompare(String(vb ?? ''));
        },
        onCellValueChanged: (e: NewValueParams) => {
          void window.api.setCell(sheet, cellToRef({ row: (e.data as Row).__row, col: absCol }), String(e.newValue ?? ''));
        },
        valueSetter: () => true,
        cellClass: (p: CellClassParams) => {
          const c = cellOf(p as never);
          const cls: string[] = [];
          if (c?.type === 'number') cls.push('cell-num');
          if (props.workbookStyle) cls.push('cell-wb');
          else if (c?.type === 'error') cls.push('cell-err');
          else if (c?.formula) cls.push('cell-formula');
          else if (c?.type === 'number') cls.push('cell-input');
          const sel = ctxRef.current.selected;
          if (sel && c && sel === c.ref) cls.push('cell-selected');
          return cls;
        },
        cellStyle: (p: CellClassParams) => {
          const row = (p.data as Row)?.__row;
          const hs = ctxRef.current.highlights;
          const out: Record<string, string> = { boxShadow: 'none', backgroundColor: '', backgroundImage: '', color: '', fontWeight: '', fontStyle: '', textAlign: '', fontFamily: '', fontSize: '' };
          const wb = wbRef.current;
          if (wb && row !== undefined) {
            const c = cellOf(p as never);
            const ri = row - r.start.row;
            const st = effectiveStyle(wb.table, wb.ids[ri]?.[i], c ? wb.conditional.get(c.ref) : undefined);
            if (st.fill) out.backgroundColor = st.fill;
            const color = c?.formatColor ?? st.font?.color;
            if (color) out.color = color;
            if (st.font?.bold) out.fontWeight = '700';
            if (st.font?.italic) out.fontStyle = 'italic';
            if (st.hAlign && st.hAlign !== 'general') out.textAlign = textAlign(c, st);
          }
          if (row === undefined || !hs.length) return out;
          for (const h of hs) {
            if (row < h.r.start.row || row > h.r.end.row || absCol < h.r.start.col || absCol > h.r.end.col) continue;
            const c = `var(${REF_COLORS[h.color]})`;
            const sh: string[] = [];
            if (row === h.r.start.row) sh.push(`inset 0 2px 0 0 ${c}`);
            if (row === h.r.end.row) sh.push(`inset 0 -2px 0 0 ${c}`);
            if (absCol === h.r.start.col) sh.push(`inset 2px 0 0 0 ${c}`);
            if (absCol === h.r.end.col) sh.push(`inset -2px 0 0 0 ${c}`);
            const tint = `color-mix(in srgb, ${c} 10%, transparent)`;
            return { ...out, boxShadow: sh.join(', ') || 'none', ...(out.backgroundColor ? { backgroundImage: `linear-gradient(${tint}, ${tint})` } : { backgroundColor: tint }) };
          }
          return out;
        },
      };
      defs.push(def);
    }
    return defs;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [range, sheet, mode, headerRow, props.showFormulas, (props.editableColumns ?? []).join(','), cells.length ? cells[0].map((c) => c.formatted).join('|') : '', !!props.workbookStyle, props.workbookStyle?.ids[0]?.join(',')]);

  const rowData = useMemo<Row[]>(
    () =>
      bodyCells.map((line, i) => {
        const row: Row = { __row: bodyStartRow + i };
        line.forEach((c, j) => (row[`c${j}`] = c));
        return row;
      }),
    [bodyCells, bodyStartRow],
  );
  const pinnedBottom = props.totalsRow && rowData.length > 1 ? [rowData[rowData.length - 1]] : undefined;
  const mainRows = pinnedBottom ? rowData.slice(0, -1) : rowData;

  // Redraw outlines/selection/source styling when they change.
  useEffect(() => {
    apiRef.current?.refreshCells({ force: true });
  }, [ctx, props.workbookStyle]);

  // Flash cells that a recalculation changed (keys come from the main process).
  const flash = useStore((s) => s.flash);
  useEffect(() => {
    const api = apiRef.current;
    if (!api || !flash.nonce) return;
    const t = setTimeout(() => {
      const prefix = `${sheet}!`.toUpperCase();
      const byRow = new Map<number, string[]>();
      for (const k of flash.keys) {
        if (!k.toUpperCase().startsWith(prefix)) continue;
        const p = parseRange(k.slice(prefix.length))?.start;
        if (!p || p.row < r.start.row || p.row > r.end.row || p.col < r.start.col || p.col > r.end.col) continue;
        byRow.set(p.row, [...(byRow.get(p.row) ?? []), indexToCol(p.col)]);
      }
      for (const [row, cols] of byRow) {
        const node = api.getRowNode(String(row)) ?? api.getPinnedBottomRow(0);
        if (node && (node.data as Row | undefined)?.__row === row) api.flashCells({ rowNodes: [node], columns: cols });
      }
    }, 60);
    return () => clearTimeout(t);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [flash.nonce]);

  // Scroll to the selected cell on "reveal".
  useEffect(() => {
    const api = apiRef.current;
    const sel = getState().selection;
    if (!api || !sel || sel.sheet !== sheet) return;
    const p = parseRange(sel.ref)?.start;
    if (!p) return;
    const idx = p.row - bodyStartRow;
    if (idx >= 0 && idx < mainRows.length) {
      api.ensureIndexVisible(idx, 'middle');
      api.ensureColumnVisible(indexToCol(p.col));
      const node = api.getDisplayedRowAtIndex(idx);
      if (node) api.flashCells({ rowNodes: [node], columns: [indexToCol(p.col)] });
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [reveal]);

  const onCellClicked = (e: CellClickedEvent) => {
    const colId = e.column.getColId();
    if (colId === '__rownum' || !e.data) return;
    const c = cellOf({ data: e.data as Row, colDef: e.colDef });
    const ref = c?.ref ?? `${colId}${(e.data as Row).__row + 1}`;
    selectCell({ sheet, ref }, { formula: c?.formula ?? null });
  };

  return (
    <div className={`grid-host ${props.workbookStyle ? 'wb-table' : ''}`} data-testid={props.testId} data-sheet={sheet} data-range={range} data-style={props.workbookStyle ? 'workbook' : 'app'}>
      <AgGridReact
        theme={props.workbookStyle ? tableWbTheme : gridTheme}
        columnDefs={colDefs}
        rowData={mainRows}
        pinnedBottomRowData={pinnedBottom}
        getRowId={(p) => String((p.data as Row).__row)}
        getRowClass={(p) => (p.node.rowPinned ? 'totals' : undefined)}
        defaultColDef={{ resizable: true }}
        context={ctx}
        suppressCellFocus={false}
        singleClickEdit={false}
        stopEditingWhenCellsLoseFocus
        onGridReady={(e: GridReadyEvent) => (apiRef.current = e.api)}
        onCellClicked={onCellClicked}
        onCellDoubleClicked={(e) => {
          if (e.colDef.editable) return;
          setState((s) => ({ focusFormula: s.focusFormula + 1 }));
        }}
        animateRows={false}
      />
    </div>
  );
}
