/**
 * Sheet view (sheet tabs and sheetView tiles): the workbook's own layout and formatting
 * on AG Grid Community.
 *
 * - Cells and styles are fetched per block of rows around the viewport (never the whole
 *   sheet), and the visible blocks are re-fetched after every recalculation, so live
 *   conditional formats follow edits.
 * - Column widths, row heights, hidden rows/columns, frozen panes and gridlines come from
 *   the core's SheetLayout. Merges are drawn as overlays inside the grid's scrolling row
 *   container (so they scroll with the rows; the covered cells stay in the grid); one-row
 *   merges in frozen top rows span with AG Grid's colSpan; a merge that crosses a frozen
 *   pane, or a taller merge inside frozen rows, is shown unmerged.
 * - "Workbook colours" draws the workbook's fills, fonts, borders and conditional formats
 *   on a light sheet surface in both app themes; "NextCell theme" uses the app's colours.
 * - Reference outlines and selection work as before (row-id = 0-based row, col-id = letter).
 */
import { useCallback, useEffect, useMemo, useRef, useState, type ReactElement } from 'react';
import { createPortal } from 'react-dom';
import { AgGridReact } from 'ag-grid-react';
import {
  themeQuartz,
  type CellClassParams,
  type CellClickedEvent,
  type CellMouseDownEvent,
  type CellMouseOverEvent,
  type ColDef,
  type ColSpanParams,
  type GridApi,
  type GridReadyEvent,
  type IRowNode,
  type ITooltipParams,
} from 'ag-grid-community';
import type { CellData, CellStyle, ConditionalCellFormat, SheetLayout, WorkbookStyles } from '@shared/ipc';
import { cellToRef, indexToCol, parseCell, parseRange, type RangePos } from '@shared/a1';
import { getState, selectCell, setState, useStore, type Highlight } from '../store';
import { gridTheme } from './SheetGrid';
import { cellCss, effectiveStyle, textAlign } from '../lib/cellStyle';
import { addStyles, draftStyleTable, styleTable } from '../lib/workbookStyles';

const BLOCK = 100;
const REF_COLORS = ['--s1', '--s2', '--s3', '--s4', '--s5', '--s6', '--s7', '--s8'];
/** Workbook colours mode: Excel-like light sheet surface; headers follow the app theme. */
const SHEET_GRID = '#E1E1E1';
const wbParams = {
  backgroundColor: '#FFFFFF',
  foregroundColor: '#000000',
  headerBackgroundColor: 'var(--surface-2)',
  headerTextColor: 'var(--muted)',
  borderColor: 'var(--border)',
  // Gridlines are drawn per cell (see styleFor): Excel hides them under fills.
  rowBorder: false,
  columnBorder: false,
  accentColor: '#2563eb',
  fontFamily: 'var(--sheet-font)',
  fontSize: 14,
  headerFontSize: 11,
  headerFontWeight: 600,
  rowHeight: 20,
  headerHeight: 24,
  spacing: 4,
  wrapperBorder: false,
  wrapperBorderRadius: 0,
  oddRowBackgroundColor: '#FFFFFF',
  rowHoverColor: 'transparent',
  selectedRowBackgroundColor: 'transparent',
  cellHorizontalPadding: 3,
} as const;
const wbTheme = themeQuartz.withParams(wbParams);

/** Inline style keys the grid sets; each is reset to '' when unused (AG Grid never removes old inline styles). */
const STYLE_KEYS = [
  'backgroundColor', 'backgroundImage', 'backgroundSize', 'backgroundPosition', 'backgroundRepeat', 'color', 'fontFamily', 'fontSize', 'fontWeight', 'fontStyle',
  'textDecoration', 'justifyContent', 'textAlign', 'alignItems', 'whiteSpace', 'overflowWrap', 'overflow', 'paddingLeft', 'paddingRight', 'boxShadow', 'display', 'zIndex', 'lineHeight',
];
const blankStyle = (): Record<string, string> => Object.fromEntries(STYLE_KEYS.map((k) => [k, '']));

interface Row {
  __row: number;
}
interface Area {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}
interface RowEntry {
  cells: CellData[];
  ids: number[] | null;
}

export interface WorkbookGridProps {
  sheet: string;
  range: string;
  testId?: string;
  showFormulas?: boolean;
  /** 'draft': show the agent's unaccepted draft (cells it wrote are highlighted). */
  view?: 'draft';
  /** Draft cells ("A1" refs) to highlight. */
  draftCells?: Set<string> | null;
}

const toArea = (r: RangePos): Area => ({ r1: r.start.row, c1: r.start.col, r2: r.end.row, c2: r.end.col });
const inArea = (a: Area, row: number, col: number) => row >= a.r1 && row <= a.r2 && col >= a.c1 && col <= a.c2;

export function WorkbookGrid({ sheet, range, testId, showFormulas, view, draftCells }: WorkbookGridProps) {
  const baseId = useStore((s) => s.workbook?.id ?? '');
  // Formatting edits (and, for the draft, any draft change) need fresh style tables and layout.
  const formatRevision = useStore((s) => s.workbook?.formatRevision ?? 0);
  const draftRevision = useStore((s) => (view === 'draft' ? s.revision : 0));
  const wbId = baseId ? `${baseId}|${formatRevision}${view === 'draft' ? `|draft|${draftRevision}` : ''}` : '';
  const api = useMemo(
    () =>
      view === 'draft'
        ? { getCells: window.api.draftCells, getStyles: window.api.draftStyles, sheetLayout: window.api.draftLayout, styles: (id: string) => draftStyleTable(id) }
        : { getCells: window.api.getCells, getStyles: window.api.getStyles, sheetLayout: window.api.sheetLayout, styles: (id: string) => styleTable(id) },
    [view],
  );
  const hasStyles = useStore((s) => s.workbook?.styles ?? false);
  const sheetColors = useStore((s) => s.sheetColors);
  const revision = useStore((s) => s.revision);
  const highlights = useStore((s) => s.highlights);
  const selection = useStore((s) => s.selection);
  const reveal = useStore((s) => s.reveal);
  const flash = useStore((s) => s.flash);
  // Highlight-to-agent: a dragged range (Shift-click extends), drawn in the accent colour.
  const pickedRange = useStore((s) => (s.picks.range && s.picks.range.sheet.toLowerCase() === sheet.toLowerCase() ? s.picks.range.range : null));
  const [table, setTable] = useState<WorkbookStyles | null>(null);
  const [layout, setLayout] = useState<SheetLayout | null | undefined>(hasStyles ? undefined : null);
  const [tick, setTick] = useState(0);
  const apiRef = useRef<GridApi | null>(null);
  const hostRef = useRef<HTMLDivElement | null>(null);
  const [containers, setContainers] = useState<{ center: HTMLElement | null; left: HTMLElement | null }>({ center: null, left: null });
  const styled = hasStyles && sheetColors === 'workbook' && !!table;

  // ---- workbook style table and sheet layout
  useEffect(() => {
    let alive = true;
    if (!hasStyles || !wbId) {
      setLayout(null);
      return;
    }
    setLayout(undefined);
    void Promise.all([api.styles(wbId), api.sheetLayout(sheet).catch(() => null)]).then(([t, l]) => {
      if (!alive) return;
      setTable(t);
      setLayout(l);
    });
    return () => {
      alive = false;
    };
  }, [hasStyles, wbId, sheet, api]);

  const r = useMemo(() => parseRange(range)!, [range]);
  const area = useMemo(() => toArea(r), [r]);

  // ---- geometry
  const geo = useMemo(() => {
    const hiddenRows = new Set((layout?.hiddenRows ?? []).map((x) => x - 1));
    const heights = new Map((layout?.rowHeights ?? []).map(([row, px]) => [row - 1, px] as const));
    const hiddenCol = (c: number) => (layout?.hiddenCols ?? []).some(([a, b]) => c + 1 >= a && c + 1 <= b);
    const widthOf = (c: number) => {
      const hit = layout?.colWidths.find(([a, b]) => c + 1 >= a && c + 1 <= b);
      return hit ? hit[2] : (layout?.defaultColWidthPx ?? 110);
    };
    const frozenRows = area.r1 === 0 && layout && layout.frozenRows > 0 && layout.frozenRows <= 30 ? layout.frozenRows : 0;
    const frozenCols = area.c1 === 0 && layout && layout.frozenCols > 0 && layout.frozenCols <= 10 ? layout.frozenCols : 0;
    const rows: number[] = [];
    for (let row = area.r1; row <= area.r2; row++) if (!hiddenRows.has(row)) rows.push(row);
    const visibleCols: number[] = [];
    for (let c = area.c1; c <= area.c2; c++) if (!hiddenCol(c)) visibleCols.push(c);
    const nextRow = new Map<number, number>();
    for (let i = 0; i + 1 < rows.length; i++) nextRow.set(rows[i], rows[i + 1]);
    const nextCol = new Map<number, number>();
    for (let i = 0; i + 1 < visibleCols.length; i++) nextCol.set(visibleCols[i], visibleCols[i + 1]);
    // Merges inside the shown range; rows → merges covering them.
    const merges: Area[] = [];
    for (const m of layout?.merges ?? []) {
      const p = parseRange(m);
      if (!p) continue;
      const a = toArea(p);
      if (a.r2 < area.r1 || a.r1 > area.r2 || a.c2 < area.c1 || a.c1 > area.c2) continue;
      // A merge across a frozen pane, or inside frozen columns, is shown unmerged.
      if ((frozenRows && a.r1 < frozenRows && a.r2 >= frozenRows) || (frozenCols && a.c1 < frozenCols)) continue;
      merges.push({ r1: Math.max(a.r1, area.r1), c1: Math.max(a.c1, area.c1), r2: Math.min(a.r2, area.r2), c2: Math.min(a.c2, area.c2) });
    }
    const mergeRows = new Map<number, Area[]>();
    for (const m of merges) for (let row = m.r1; row <= m.r2; row++) mergeRows.set(row, [...(mergeRows.get(row) ?? []), m]);
    const mergeAt = (row: number, col: number) => mergeRows.get(row)?.find((m) => col >= m.c1 && col <= m.c2);
    return {
      rows,
      pinnedRows: rows.filter((x) => x < frozenRows),
      mainRows: rows.filter((x) => x >= frozenRows),
      frozenCols,
      heights,
      hiddenCol,
      widthOf,
      firstRow: rows[0],
      firstCol: visibleCols[0],
      nextRow,
      nextCol,
      merges,
      mergeAt,
      defaultHeight: layout?.defaultRowHeightPx,
      gridLines: layout?.showGridLines !== false,
    };
  }, [layout, area]);

  const rowData = useMemo<Row[]>(() => geo.mainRows.map((row) => ({ __row: row })), [geo]);
  const pinnedTop = useMemo<Row[] | undefined>(() => (geo.pinnedRows.length ? geo.pinnedRows.map((row) => ({ __row: row })) : undefined), [geo]);
  const indexOfRow = useMemo(() => new Map(geo.mainRows.map((row, i) => [row, i] as const)), [geo]);

  // ---- windowed cell + style cache
  const cache = useRef({
    key: '',
    rows: new Map<number, RowEntry>(),
    cf: new Map<number, Map<number, ConditionalCellFormat>>(),
    blocks: new Map<number, number>(),
    inflight: new Set<number>(),
    gen: 0,
    window: { lo: 0, hi: 0 },
  });
  const cacheKey = `${wbId}|${sheet}|${range}|${hasStyles}`;
  if (cache.current.key !== cacheKey) cache.current = { key: cacheKey, rows: new Map(), cf: new Map(), blocks: new Map(), inflight: new Set(), gen: 0, window: { lo: 0, hi: 0 } };

  const refreshPending = useRef(false);
  const scheduleRefresh = useCallback(() => {
    if (refreshPending.current) return;
    refreshPending.current = true;
    requestAnimationFrame(() => {
      refreshPending.current = false;
      apiRef.current?.refreshCells({ force: true });
      setTick((t) => t + 1);
    });
  }, []);

  const fetchVisibleRef = useRef<() => void>(() => {});
  const fetchBlock = useCallback(
    async (b: number) => {
      const c = cache.current;
      const gen = c.gen;
      const r1 = Math.max(area.r1, b * BLOCK);
      const r2 = Math.min(area.r2, b * BLOCK + BLOCK - 1);
      if (r1 > r2) return;
      c.inflight.add(b);
      const rng = `${indexToCol(area.c1)}${r1 + 1}:${indexToCol(area.c2)}${r2 + 1}`;
      try {
        const [cells, st] = await Promise.all([api.getCells(sheet, rng), hasStyles ? api.getStyles(sheet, rng).catch(() => null) : Promise.resolve(null)]);
        if (cache.current !== c) return;
        cells.forEach((line, i) => c.rows.set(r1 + i, { cells: line, ids: st?.ids[i] ?? null }));
        for (let row = r1; row <= r2; row++) c.cf.delete(row);
        if (st) {
          const t = await api.styles(wbId);
          if (t) addStyles(t, st.added);
          for (const f of st.conditional) {
            const p = parseCell(f.ref);
            if (!p) continue;
            let m = c.cf.get(p.row);
            if (!m) c.cf.set(p.row, (m = new Map()));
            m.set(p.col, f);
          }
        }
        c.blocks.set(b, gen);
        scheduleRefresh();
      } catch {
        /* workbook closed or engine lost: the app reports it */
      } finally {
        c.inflight.delete(b);
        if (cache.current === c && c.gen !== gen) fetchVisibleRef.current();
      }
    },
    [area, sheet, hasStyles, wbId, scheduleRefresh, api],
  );

  const fetchVisible = useCallback(() => {
    const api = apiRef.current;
    const c = cache.current;
    if (!api || api.isDestroyed()) return;
    let lo = Infinity;
    let hi = -Infinity;
    const first = api.getFirstDisplayedRowIndex();
    const last = api.getLastDisplayedRowIndex();
    for (const idx of [first, last]) {
      const row = (api.getDisplayedRowAtIndex(idx)?.data as Row | undefined)?.__row;
      if (row === undefined) continue;
      lo = Math.min(lo, row);
      hi = Math.max(hi, row);
    }
    if (lo === Infinity) {
      lo = area.r1;
      hi = Math.min(area.r2, area.r1 + 60);
    }
    lo = Math.max(area.r1, lo - 40);
    hi = Math.min(area.r2, hi + 40);
    // Anchors of merges reaching into the window hold the text drawn there.
    for (const m of geo.merges) if (m.r2 >= lo && m.r1 < lo) lo = Math.max(area.r1, Math.min(lo, m.r1));
    c.window = { lo, hi };
    const blocks = new Set<number>();
    for (let b = Math.floor(lo / BLOCK); b <= Math.floor(hi / BLOCK); b++) blocks.add(b);
    for (const row of geo.pinnedRows) blocks.add(Math.floor(row / BLOCK));
    for (const b of blocks) if (c.blocks.get(b) !== c.gen && !c.inflight.has(b)) void fetchBlock(b);
    // Bound memory on very long sheets: drop blocks far from the viewport.
    const keepLo = Math.floor(lo / BLOCK) - 6;
    const keepHi = Math.floor(hi / BLOCK) + 6;
    for (const b of [...c.blocks.keys()]) {
      if (blocks.has(b) || (b >= keepLo && b <= keepHi)) continue;
      c.blocks.delete(b);
      for (let row = b * BLOCK; row < b * BLOCK + BLOCK; row++) {
        c.rows.delete(row);
        c.cf.delete(row);
      }
    }
  }, [area, geo, fetchBlock]);
  fetchVisibleRef.current = fetchVisible;

  // Recalculations (any edit) make every cached block stale; the visible ones are re-fetched.
  useEffect(() => {
    cache.current.gen++;
    fetchVisible();
  }, [revision, fetchVisible]);

  // ---- per-render context read by the cell callbacks
  const ctx = useMemo(() => {
    const hs = highlights
      .filter((h: Highlight) => h.sheet.toLowerCase() === sheet.toLowerCase())
      .map((h) => ({ color: h.color, a: parseRange(h.range) }))
      .filter((h): h is { color: number; a: RangePos } => !!h.a)
      .map((h) => ({ color: h.color, a: toArea(h.a) }));
    const sel = selection && selection.sheet === sheet ? parseCell(selection.ref) : null;
    const pr = pickedRange ? parseRange(pickedRange) : null;
    return { hs, sel, pick: pr ? toArea(pr) : null };
  }, [highlights, selection, sheet, pickedRange]);
  const ctxRef = useRef(ctx);
  ctxRef.current = ctx;
  const live = useRef({ styled, table, geo, draftCells });
  live.current = { styled, table, geo, draftCells };

  const entry = (row: number) => cache.current.rows.get(row);
  const cellAt = (row: number, col: number): CellData | undefined => entry(row)?.cells[col - area.c1];
  const baseStyle = (row: number, col: number): CellStyle | undefined => {
    const t = live.current.table;
    const id = entry(row)?.ids?.[col - area.c1];
    return t ? (id !== undefined ? t.styles[id] : t.styles[0]) : undefined;
  };
  const selectedArray = (): Area | null => {
    const sel = ctxRef.current.sel;
    if (!sel) return null;
    const ar = cellAt(sel.row, sel.col)?.arrayRange;
    const p = ar ? parseRange(ar) : null;
    return p ? toArea(p) : null;
  };

  /** Inset shadows + tint for reference outlines (and the selected array formula's range). */
  const outlineFor = (row: number, col: number, m?: Area): { shadows: string[]; tint: string | null } => {
    const shadows: string[] = [];
    let tint: string | null = null;
    const top = m ? m.r1 : row, bottom = m ? m.r2 : row, left = m ? m.c1 : col, right = m ? m.c2 : col;
    for (const h of ctxRef.current.hs) {
      if (!(bottom >= h.a.r1 && top <= h.a.r2 && right >= h.a.c1 && left <= h.a.c2)) continue;
      const c = `var(${REF_COLORS[h.color]})`;
      if (top <= h.a.r1) shadows.push(`inset 0 2px 0 0 ${c}`);
      if (bottom >= h.a.r2) shadows.push(`inset 0 -2px 0 0 ${c}`);
      if (left <= h.a.c1) shadows.push(`inset 2px 0 0 0 ${c}`);
      if (right >= h.a.c2) shadows.push(`inset -2px 0 0 0 ${c}`);
      tint = `color-mix(in srgb, ${c} 12%, transparent)`;
      break;
    }
    const pk = ctxRef.current.pick;
    if (pk && bottom >= pk.r1 && top <= pk.r2 && right >= pk.c1 && left <= pk.c2) {
      const c = 'var(--accent)';
      if (top <= pk.r1) shadows.unshift(`inset 0 2px 0 0 ${c}`);
      if (bottom >= pk.r2) shadows.unshift(`inset 0 -2px 0 0 ${c}`);
      if (left <= pk.c1) shadows.unshift(`inset 2px 0 0 0 ${c}`);
      if (right >= pk.c2) shadows.unshift(`inset -2px 0 0 0 ${c}`);
      tint = 'color-mix(in srgb, var(--accent) 11%, transparent)';
    }
    const arr = selectedArray();
    if (arr && inArea(arr, row, col)) {
      const c = '#2563eb';
      if (row === arr.r1) shadows.push(`inset 0 1px 0 0 ${c}`);
      if (row === arr.r2) shadows.push(`inset 0 -1px 0 0 ${c}`);
      if (col === arr.c1) shadows.push(`inset 1px 0 0 0 ${c}`);
      if (col === arr.c2) shadows.push(`inset -1px 0 0 0 ${c}`);
      tint ??= 'rgba(37, 99, 235, 0.07)';
    }
    return { shadows, tint };
  };

  /** CSS for one cell (or a merge drawn as one box). */
  const styleFor = (row: number, col: number, m?: Area): Record<string, string> => {
    const out = blankStyle();
    const { styled: st, table: t, geo: g } = live.current;
    const { shadows, tint } = outlineFor(row, col, m);
    if (!st || !t) {
      if (shadows.length) out.boxShadow = shadows.join(', ');
      else out.boxShadow = 'none';
      if (tint) out.backgroundColor = tint;
      return out;
    }
    const cell = cellAt(row, col);
    const e = entry(row);
    const cf = cache.current.cf.get(row)?.get(col);
    const s = effectiveStyle(t, e?.ids?.[col - area.c1], cf);
    const lastRow = m ? m.r2 : row;
    const lastCol = m ? m.c2 : col;
    const below = g.nextRow.get(lastRow);
    const right = g.nextCol.get(lastCol);
    const own = (rr: number, cc: number) => (rr === row && cc === col ? s : baseStyle(rr, cc));
    const borders = {
      // Top and left edges are drawn by the cell above / to the left (its bottom / right), except on the first row / column.
      top: row === g.firstRow ? s.border?.top : undefined,
      left: col === g.firstCol ? s.border?.left : undefined,
      bottom: own(lastRow, col)?.border?.bottom ?? (below !== undefined ? baseStyle(below, col)?.border?.top : undefined),
      right: own(row, lastCol)?.border?.right ?? (right !== undefined ? baseStyle(row, right)?.border?.left : undefined),
    };
    let overflow = false;
    if (!m && cell?.type === 'string' && !s.wrap && textAlign(cell, s) === 'left' && right !== undefined) {
      const next = cellAt(row, right);
      overflow = (!next || next.type === 'empty') && !g.mergeAt(row, right);
    }
    const css = cellCss(cell, s, cf, { table: t, borders, overflow });
    Object.assign(out, css.style);
    // Gridlines under everything else, and only where the cell has no fill (as Excel draws them).
    if (g.gridLines && !css.style.backgroundColor) {
      const grid = [...(overflow ? [] : [`inset -1px 0 0 0 ${SHEET_GRID}`]), `inset 0 -1px 0 0 ${SHEET_GRID}`];
      out.boxShadow = [...(out.boxShadow && out.boxShadow !== 'none' ? [out.boxShadow] : []), ...grid].join(', ');
    }
    out.display = 'flex';
    out.lineHeight = '1.2';
    if (overflow) out.zIndex = '1';
    if (shadows.length) out.boxShadow = [...shadows, ...(out.boxShadow && out.boxShadow !== 'none' ? [out.boxShadow] : [])].join(', ');
    if (tint) out.backgroundImage = [`linear-gradient(${tint}, ${tint})`, ...(out.backgroundImage ? [out.backgroundImage] : [])].join(', ');
    if (tint && css.style.backgroundSize) {
      out.backgroundSize = `100% 100%, ${out.backgroundSize}`;
      out.backgroundPosition = `0 0, ${out.backgroundPosition}`;
    }
    return out;
  };

  // ---- columns
  const colDefs = useMemo<ColDef[]>(() => {
    const defs: ColDef[] = [
      {
        headerName: '',
        colId: '__rownum',
        valueGetter: (p) => (p.data ? (p.data as Row).__row + 1 : ''),
        width: Math.max(40, 14 + 8 * String(area.r2 + 1).length),
        pinned: 'left',
        cellClass: 'rownum',
        sortable: false,
        resizable: false,
        suppressMovable: true,
      },
    ];
    for (let col = area.c1; col <= area.c2; col++) {
      const letter = indexToCol(col);
      const c = col;
      const pinnedLeft = c < geo.frozenCols;
      defs.push({
        colId: letter,
        headerName: letter,
        headerClass: 'colhdr',
        width: layout ? Math.max(geo.widthOf(c), 2) : c === area.c1 ? 150 : 110,
        minWidth: 2,
        hide: geo.hiddenCol(c),
        pinned: pinnedLeft ? 'left' : undefined,
        sortable: false,
        suppressMovable: true,
        editable: false,
        // Merges are drawn as overlays (every covered cell stays in the grid); only one-row
        // merges in frozen top rows, which overlays cannot reach, span with colSpan.
        colSpan: (p: ColSpanParams) => {
          const row = (p.data as Row | undefined)?.__row;
          if (row === undefined || !p.node?.rowPinned) return 1;
          const m = live.current.geo.mergeAt(row, c);
          if (!m || m.r1 !== m.r2 || m.c1 !== c) return 1;
          let n = 0;
          for (let k = m.c1; k <= m.c2; k++) if (!live.current.geo.hiddenCol(k)) n++;
          return Math.max(1, n);
        },
        valueGetter: (p) => {
          const row = (p.data as Row | undefined)?.__row;
          if (row === undefined) return '';
          const cell = cellAt(row, c);
          if (!cell) return '';
          return showFormulas && cell.formula ? cell.formula : cell.formatted;
        },
        tooltipValueGetter: (p: ITooltipParams) => {
          const row = (p.data as Row | undefined)?.__row;
          const cell = row === undefined ? undefined : cellAt(row, c);
          if (cell?.formatFallback) return 'This number format is not reproduced; the value is shown in General format.';
          if (cell?.arrayRange && !cell.formula) return `Part of the array formula in ${parseRange(cell.arrayRange) ? cellToRef(parseRange(cell.arrayRange)!.start) : cell.arrayRange}`;
          return undefined;
        },
        cellClass: (p: CellClassParams) => {
          const row = (p.data as Row | undefined)?.__row;
          if (row === undefined) return [];
          const cell = cellAt(row, c);
          const cls: string[] = [];
          if (!live.current.styled) {
            if (cell?.type === 'number') cls.push('cell-num');
            if (cell?.type === 'error') cls.push('cell-err');
            else if (cell?.formula) cls.push('cell-formula');
            else if (cell?.type === 'number') cls.push('cell-input');
          } else cls.push('wb-cell');
          if (cell?.formatFallback) cls.push('cell-fallback');
          if (live.current.draftCells?.has(`${indexToCol(c)}${row + 1}`)) cls.push('cell-draft');
          const m = live.current.geo.mergeAt(row, c);
          const spanned = !!m && !!p.node?.rowPinned && m.r1 === m.r2;
          if (m && !spanned) cls.push('cell-under-merge');
          const sel = ctxRef.current.sel;
          if (sel && (sel.row === row && sel.col === c ? true : spanned && m!.c1 === c && inArea(m!, sel.row, sel.col))) cls.push('cell-selected');
          return cls;
        },
        cellStyle: (p: CellClassParams) => {
          const row = (p.data as Row | undefined)?.__row;
          if (row === undefined) return blankStyle();
          const m = live.current.geo.mergeAt(row, c);
          return styleFor(row, c, m && p.node?.rowPinned && m.r1 === m.r2 && m.c1 === c ? m : undefined) as never;
        },
      });
    }
    return defs;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [area, geo, layout, showFormulas]);

  // Redraw outlines/selection/colours when they change.
  useEffect(() => {
    apiRef.current?.refreshCells({ force: true });
  }, [ctx, styled]);

  // Flash cells a recalculation changed.
  useEffect(() => {
    const api = apiRef.current;
    if (!api || !flash.nonce) return;
    const t = setTimeout(() => {
      const prefix = `${sheet}!`.toUpperCase();
      const byRow = new Map<number, string[]>();
      for (const k of flash.keys) {
        if (!k.toUpperCase().startsWith(prefix)) continue;
        const p = parseRange(k.slice(prefix.length))?.start;
        if (!p || !inArea(area, p.row, p.col)) continue;
        byRow.set(p.row, [...(byRow.get(p.row) ?? []), indexToCol(p.col)]);
      }
      for (const [row, cols] of byRow) {
        let node: IRowNode | undefined = api.getRowNode(String(row));
        if (!node) for (let i = 0; i < api.getPinnedTopRowCount(); i++) if ((api.getPinnedTopRow(i)?.data as Row | undefined)?.__row === row) node = api.getPinnedTopRow(i);
        if (node) api.flashCells({ rowNodes: [node], columns: cols });
      }
    }, 120);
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
    const idx = indexOfRow.get(p.row);
    if (idx !== undefined) api.ensureIndexVisible(idx, 'middle');
    api.ensureColumnVisible(indexToCol(p.col));
    const node = idx !== undefined ? api.getDisplayedRowAtIndex(idx) : undefined;
    if (node) api.flashCells({ rowNodes: [node], columns: [indexToCol(p.col)] });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [reveal]);

  /** Drag across cells to select a range for the agent; Shift-click extends from the selected cell. */
  const drag = useRef<{ anchor: { row: number; col: number }; moved: boolean } | null>(null);
  const cellOf = (e: { column: { getColId(): string }; data?: unknown }): { row: number; col: number } | null => {
    const colId = e.column.getColId();
    if (colId === '__rownum' || !e.data) return null;
    return { row: (e.data as Row).__row, col: parseCell(`${colId}1`)!.col };
  };
  const setPicked = (a: { row: number; col: number }, b: { row: number; col: number }) => {
    const r1 = Math.min(a.row, b.row), r2 = Math.max(a.row, b.row), c1 = Math.min(a.col, b.col), c2 = Math.max(a.col, b.col);
    const range = `${cellToRef({ row: r1, col: c1 })}:${cellToRef({ row: r2, col: c2 })}`;
    const cur = getState().picks;
    if (cur.range?.sheet === sheet && cur.range.range === range) return;
    setState({ picks: { components: [], chart: null, range: { sheet, range } } });
  };
  const onCellMouseDown = (e: CellMouseDownEvent) => {
    const ev = e.event as MouseEvent | undefined;
    const at = cellOf(e);
    if (!at || (ev && ev.button !== 0)) return;
    // Shift extends from the start of the picked range, else from the selected cell.
    const pk = ctxRef.current.pick;
    const from = pk ? { row: pk.r1, col: pk.c1 } : ctxRef.current.sel;
    if (ev?.shiftKey && from) {
      setPicked(from, at);
      drag.current = { anchor: from, moved: true };
    } else drag.current = { anchor: at, moved: false };
    const up = () => {
      window.removeEventListener('mouseup', up);
      setTimeout(() => (drag.current = null), 0);
    };
    window.addEventListener('mouseup', up);
  };
  const onCellMouseOver = (e: CellMouseOverEvent) => {
    const d = drag.current;
    const at = cellOf(e);
    if (!d || !at || ((e.event as MouseEvent | undefined)?.buttons ?? 1) === 0) return;
    if (at.row === d.anchor.row && at.col === d.anchor.col && !d.moved) return;
    d.moved = true;
    setPicked(d.anchor, at);
  };

  const onCellClicked = (e: CellClickedEvent) => {
    // The end of a drag or a Shift-click keeps the range; a plain click clears it.
    if (drag.current?.moved || (e.event as MouseEvent | undefined)?.shiftKey) return;
    if (getState().picks.range) setState((s) => ({ picks: { ...s.picks, range: null } }));
    const colId = e.column.getColId();
    if (colId === '__rownum' || !e.data) return;
    const row = (e.data as Row).__row;
    const col = parseCell(`${colId}1`)!.col;
    const m = geo.mergeAt(row, col);
    const at = m ? { row: m.r1, col: m.c1 } : { row, col };
    const c = cellAt(at.row, at.col);
    selectCell({ sheet, ref: cellToRef(at) }, { formula: c?.formula ?? null });
  };

  /**
   * A layer of our own inside the grid's scrolling row container (AG Grid 37: one native
   * scroller, `.ag-grid-viewport`; rows are translated inside `.ag-grid-scrolling-container`,
   * pinned columns and the header are sticky). The layer scrolls with the rows; a clip keeps
   * it from drawing over the sticky header, frozen rows and the row-number / frozen columns.
   */
  const layerRef = useRef<HTMLElement | null>(null);
  const scrollPos = useRef({ top: 0, left: 0 });
  const pinnedLeftWidth = () =>
    (apiRef.current?.getAllDisplayedColumns() ?? []).filter((c) => c.getPinned() === 'left').reduce((n, c) => n + c.getActualWidth(), 0);
  const clipLayer = () => {
    const el = layerRef.current;
    if (!el) return;
    el.style.clipPath = `inset(${scrollPos.current.top}px 0 0 ${scrollPos.current.left + pinnedLeftWidth()}px)`;
  };
  const findContainers = () => {
    const host = hostRef.current;
    if (!host) return;
    const parent = host.querySelector<HTMLElement>('.ag-grid-scrolling-container');
    if (!parent) return;
    let el = parent.querySelector<HTMLElement>(':scope > .merge-layer');
    if (!el) {
      el = document.createElement('div');
      el.className = 'merge-layer';
      parent.appendChild(el);
    }
    layerRef.current = el;
    clipLayer();
    setContainers((cur) => (cur.center === el ? cur : { center: el, left: null }));
  };

  const viewportTimer = useRef(0);
  const onViewport = () => {
    if (viewportTimer.current) return;
    viewportTimer.current = requestAnimationFrame(() => {
      viewportTimer.current = 0;
      fetchVisible();
      setTick((t) => t + 1);
    });
  };

  if (layout === undefined) return <div className="grid-host" data-testid={testId} data-sheet={sheet} data-range={range} data-loading="1" />;

  const theme = styled ? wbTheme : gridTheme;
  return (
    <div
      ref={hostRef}
      className={`grid-host ${styled ? 'wb-surface' : ''} ${pickedRange ? 'has-pick' : ''}`}
      data-testid={testId}
      data-sheet={sheet}
      data-range={range}
      data-colors={styled ? 'workbook' : 'app'}
    >
      <AgGridReact
        theme={theme}
        columnDefs={colDefs}
        rowData={rowData}
        pinnedTopRowData={pinnedTop}
        getRowId={(p) => String((p.data as Row).__row)}
        getRowHeight={(p) => {
          const row = (p.data as Row | undefined)?.__row;
          if (row === undefined || geo.defaultHeight === undefined) return undefined;
          return Math.max(2, geo.heights.get(row) ?? geo.defaultHeight);
        }}
        defaultColDef={{ resizable: true }}
        suppressCellFocus={false}
        tooltipShowDelay={400}
        onGridReady={(e: GridReadyEvent) => {
          apiRef.current = e.api;
          requestAnimationFrame(() => {
            findContainers();
            fetchVisible();
          });
        }}
        onFirstDataRendered={() => {
          findContainers();
          fetchVisible();
        }}
        onViewportChanged={onViewport}
        onBodyScroll={(e) => {
          scrollPos.current = { top: e.top, left: e.left };
          clipLayer();
          onViewport();
        }}
        onColumnResized={() => {
          clipLayer();
          setTick((t) => t + 1);
        }}
        onCellClicked={onCellClicked}
        onCellMouseDown={onCellMouseDown}
        onCellMouseOver={onCellMouseOver}
        onCellDoubleClicked={() => setState((s) => ({ focusFormula: s.focusFormula + 1 }))}
        animateRows={false}
      />
      {containers.center && createPortal(mergeBoxes(tick), containers.center)}
    </div>
  );

  /** Merged ranges, drawn as one box over the cells they cover (re-drawn on `tick`). */
  function mergeBoxes(_tick: number): ReactElement[] | null {
    const api = apiRef.current;
    if (!api || api.isDestroyed()) return null;
    const { lo, hi } = cache.current.window;
    const out: ReactElement[] = [];
    const offset = pinnedLeftWidth();
    for (const m of geo.merges) {
      if (m.r2 < lo - 60 || m.r1 > hi + 60) continue;
      let top: number | null = null;
      let height = 0;
      for (let row = m.r1; row <= m.r2; row++) {
        const node = api.getRowNode(String(row));
        if (!node || node.rowTop === null || node.rowPinned) continue;
        if (top === null) top = node.rowTop;
        height += node.rowHeight ?? 0;
      }
      let left: number | null = null;
      let width = 0;
      for (let col = m.c1; col <= m.c2; col++) {
        const column = api.getColumn(indexToCol(col));
        if (!column || !column.isVisible()) continue;
        if (left === null) left = offset + (column.getLeft() ?? 0);
        width += column.getActualWidth();
      }
      if (top === null || left === null || !height || !width) continue;
      const anchor = cellAt(m.r1, m.c1);
      const style = styleFor(m.r1, m.c1, m);
      if (!live.current.styled) {
        style.backgroundColor = style.backgroundColor || 'var(--surface)';
        style.display = 'flex';
        style.alignItems = 'center';
        style.justifyContent = anchor?.type === 'number' ? 'flex-end' : 'flex-start';
      } else style.backgroundColor = style.backgroundColor || '#FFFFFF';
      const sel = ctxRef.current.sel;
      const selected = !!sel && inArea(m, sel.row, sel.col);
      const css: Record<string, string> = {};
      for (const [k, v] of Object.entries(style)) if (v) css[k] = v;
      out.push(
        <div
          key={`${m.r1}:${m.c1}`}
          className={`merge-overlay ${selected ? 'merge-selected' : ''}`}
          data-testid="merge-overlay"
          data-merge={`${indexToCol(m.c1)}${m.r1 + 1}:${indexToCol(m.c2)}${m.r2 + 1}`}
          style={{ ...css, top, left, width, height }}
        >
          {anchor ? (showFormulas && anchor.formula ? anchor.formula : anchor.formatted) : ''}
        </div>,
      );
    }
    return out;
  }
}
