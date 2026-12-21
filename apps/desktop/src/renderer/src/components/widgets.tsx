import { useCallback, useEffect, useMemo, useRef, useState, type ReactNode } from 'react';
import type { EChartsOption } from 'echarts';
import type { CellData, ParityReport } from '@shared/ipc';
import type { ComponentSpec } from '@shared/spec';
import { addrKey, cellToRef, parseQualified, parseRange } from '@shared/a1';
import { displayCell, formatNumber, inferFormat, type NumFormat } from '../lib/format';
import { useBinding, useRange, useRanges } from '../lib/useCells';
import { WorkbookGrid } from './WorkbookGrid';
import { addStyles, styleTable } from '../lib/workbookStyles';
import { chartData } from '../lib/chartData';
import { createLatestWins } from '../lib/latestWins';
import { selectCell, setState, useReadOnly, useStore } from '../store';
import { EChart, cssVar, palette } from './EChart';
import { SheetGrid, type TableWorkbookStyle } from './SheetGrid';

type Of<T extends ComponentSpec['type']> = Extract<ComponentSpec, { type: T }>;

/**
 * Free text written by Claude (titles, captions, notes, labels it chose). It
 * is visibly marked so it is never mistaken for a value read from a cell.
 */
export function AgentText({ text, what = 'text' }: { text: string; what?: string }) {
  return (
    <span className="agent-text" data-testid="agent-text" title={`This ${what} was written by Claude, not read from the workbook`}>
      <span className="agent-mark" aria-label="Written by Claude">✦</span>
      {text}
    </span>
  );
}

/** Slider drags: one edit per cell in flight, the newest position always applied last, one undo step. */
const setCellLatest = createLatestWins((sheet, ref, value) => window.api.setCell(sheet, ref, value, { coalesce: true }));

/** True briefly after any of the given cells changed. */
function useFlash(keys: string[]): boolean {
  const flash = useStore((s) => s.flash);
  const [on, setOn] = useState(false);
  const joined = keys.join('|');
  useEffect(() => {
    if (!flash.nonce || !keys.some((k) => flash.keys.has(k))) return;
    setOn(false);
    const raf = requestAnimationFrame(() => setOn(true));
    const t = setTimeout(() => setOn(false), 1100);
    return () => {
      cancelAnimationFrame(raf);
      clearTimeout(t);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [flash.nonce, joined]);
  return on;
}

function openSource(sheet: string, ref: string, formula?: string | null) {
  selectCell({ sheet, ref }, { formula: formula ?? null });
  setState({ rightTab: 'trace' });
}

/** Slider options are keyed by reference as the agent wrote it: "'Input sheet'!$B$26", "Inputs!B3" or "B3". */
export function sliderFor<T>(sliders: Record<string, T> | undefined, sheet: string, ref: string): T | undefined {
  if (!sliders) return undefined;
  const want = addrKey(sheet, ref).toLowerCase();
  for (const [k, v] of Object.entries(sliders)) {
    const q = parseQualified(k.trim().replace(/\$/g, ''));
    if (q && addrKey(q.sheet ?? sheet, q.text).toLowerCase() === want) return v;
  }
  return undefined;
}

export function SourceLink({ sheet, range }: { sheet: string; range: string }) {
  const first = parseRange(range)?.start;
  return (
    <span
      className="card-src"
      title="Open source cells"
      data-testid="source-link"
      onMouseDown={(e) => e.stopPropagation()}
      onClick={(e) => {
        e.stopPropagation();
        if (first) selectCell({ sheet, ref: cellToRef(first) }, { reveal: true });
      }}
    >
      {sheet}!{range}
    </span>
  );
}

// ---------------- KPI ----------------
export function KpiWidget({ c }: { c: Of<'kpi'> }) {
  const main = useRange(c.binding);
  const cmp = useRange(c.options.compareTo ?? null);
  const spark = useRange(c.options.sparkline ?? null);
  const cell = main.cells?.[0]?.[0];
  const selection = useStore((s) => s.selection);
  const key = main.binding ? addrKey(main.binding.sheet, cell?.ref ?? '') : '';
  const flashing = useFlash([key]);
  if (main.error) return <div className="card-error">{main.error}</div>;
  const fmt = (c.options.format ?? 'auto') as NumFormat;
  const value = displayCell(cell, fmt, c.options.decimals, c.options.currency);
  const base = cmp.cells?.[0]?.[0];
  let delta: ReactNode = null;
  if (cell?.type === 'number' && base?.type === 'number' && typeof cell.value === 'number' && typeof base.value === 'number') {
    const d = cell.value - base.value;
    const effFmt = fmt === 'auto' ? inferFormat(cell) : fmt;
    const good = (c.options.goodWhen ?? 'up') === 'up' ? d >= 0 : d <= 0;
    const txt = effFmt === 'percent' ? `${d >= 0 ? '+' : ''}${(d * 10000).toFixed(0)} bp` : `${d >= 0 ? '+' : ''}${base.value !== 0 ? ((d / Math.abs(base.value)) * 100).toFixed(1) : '—'}%`;
    delta = (
      <span className={`delta ${good ? 'good' : 'bad'}`} data-testid="kpi-delta">
        {txt}
      </span>
    );
  }
  const sparkVals = (spark.cells ?? []).flat().map((x) => (typeof x.value === 'number' ? x.value : null)).filter((x): x is number => x !== null);
  const isSel = selection && main.binding && selection.sheet === main.binding.sheet && selection.ref === cell?.ref;
  return (
    <div
      className="kpi"
      data-testid="kpi"
      data-ref={main.binding ? `${main.binding.sheet}!${cell?.ref}` : ''}
      onClick={() => main.binding && cell && openSource(main.binding.sheet, cell.ref, cell.formula)}
      title={cell?.formula ? `${cell.formula}` : undefined}
    >
      <div className={`kpi-value num ${cell?.type === 'error' ? 'err' : ''} ${flashing ? 'flash' : ''} ${isSel ? 'selected-src' : ''}`} data-testid="kpi-value">
        {value}
      </div>
      <div className="kpi-meta">
        {delta}
        {delta && (c.options.compareLabel ? <AgentText text={c.options.compareLabel} what="label" /> : <span>{`vs ${c.options.compareTo}`}</span>)}
      </div>
      {sparkVals.length > 1 && (
        <div className="kpi-spark" style={{ position: 'relative' }}>
          <EChart
            option={() => ({
              animation: false,
              grid: { left: 0, right: 0, top: 4, bottom: 0 },
              xAxis: { type: 'category', show: false, boundaryGap: false },
              yAxis: { type: 'value', show: false, scale: true },
              series: [{ type: 'line', data: sparkVals, symbol: 'none', lineStyle: { width: 1.5, color: cssVar('--s1') }, areaStyle: { color: cssVar('--s1'), opacity: 0.08 } }],
            })}
          />
        </div>
      )}
      {c.options.caption && (
        <div className="kpi-caption">
          <AgentText text={c.options.caption} what="caption" />
        </div>
      )}
    </div>
  );
}

// ---------------- table / sheet view ----------------
/** Source formatting of a table's range (style 'workbook', the default), re-read after edits for live conditional formats. */
function useTableStyle(binding: { sheet: string; range: string } | null, enabled: boolean): TableWorkbookStyle | null {
  const wbId = useStore((s) => s.workbook?.id);
  const hasStyles = useStore((s) => s.workbook?.styles ?? false);
  const revision = useStore((s) => s.revision);
  const [out, setOut] = useState<TableWorkbookStyle | null>(null);
  const key = binding ? `${binding.sheet}!${binding.range}` : '';
  useEffect(() => {
    let alive = true;
    if (!enabled || !hasStyles || !wbId || !binding) {
      setOut(null);
      return;
    }
    void Promise.all([styleTable(wbId), window.api.getStyles(binding.sheet, binding.range).catch(() => null)]).then(([table, st]) => {
      if (!alive) return;
      if (!table || !st) return setOut(null);
      addStyles(table, st.added);
      setOut({ table, ids: st.ids, conditional: new Map(st.conditional.map((f) => [f.ref, f])) });
    });
    return () => {
      alive = false;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [key, enabled, hasStyles, wbId, revision]);
  return out;
}

export function TableWidget({ c }: { c: Of<'table'> }) {
  const d = useRange(c.binding);
  const wbStyle = useTableStyle(d.binding, c.options.style !== 'app');
  const ro = useReadOnly();
  if (d.error) return <div className="card-error">{d.error}</div>;
  if (!d.cells || !d.binding) return null;
  return (
    <SheetGrid
      workbookStyle={c.options.style !== 'app' ? wbStyle : null}
      testId="table-grid"
      sheet={d.binding.sheet}
      range={d.binding.range}
      cells={d.cells}
      mode="table"
      headerRow={c.options.headerRow}
      editableColumns={ro ? undefined : c.options.editableColumns}
      totalsRow={c.options.totalsRow}
    />
  );
}

export function SheetViewWidget({ c }: { c: Of<'sheetView'> }) {
  const d = useBinding(c.binding);
  if (d.error) return <div className="card-error">{d.error}</div>;
  if (!d.binding) return null;
  return <WorkbookGrid testId="sheetview-grid" sheet={d.binding.sheet} range={d.binding.range} showFormulas={c.options.showFormulas} />;
}

// ---------------- chart ----------------
/** Join equal-height ranges side by side (array chart bindings). */
function useChartCells(binding: string | string[]): { cells: CellData[][] | null; error: string | null } {
  const refs = Array.isArray(binding) ? binding : [binding];
  const parts = useRanges(refs);
  return useMemo(() => {
    const err = parts.find((p) => p.error)?.error ?? null;
    if (err) return { cells: null, error: err };
    if (parts.length !== refs.length || parts.some((p) => !p.cells)) return { cells: null, error: null };
    const rows = Math.max(...parts.map((p) => p.cells!.length));
    const cells = Array.from({ length: rows }, (_, i) => parts.flatMap((p) => p.cells![i] ?? []));
    return { cells, error: null };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [parts]);
}

export function ChartWidget({ c }: { c: Of<'chart'> }) {
  const d = useChartCells(c.binding);
  const option = useCallback(
    (): EChartsOption => {
      if (!d.cells || !d.cells.length) return {};
      const { categories, series } = chartData(d.cells, c.options.seriesIn ?? 'columns', c.options.headers !== false);
      const pal = palette();
      const text = cssVar('--muted');
      const border = cssVar('--border');
      const fmt = (c.options.format && c.options.format !== 'auto' ? c.options.format : series[0]?.fmt) ?? 'number';
      const fmtVal = (v: number) => formatNumber(v, fmt, fmt === 'percent' ? 1 : undefined);
      const t = c.options.chartType;
      const tooltip = {
        trigger: (t === 'pie' || t === 'scatter' ? 'item' : 'axis') as 'item' | 'axis',
        backgroundColor: cssVar('--surface'),
        borderColor: border,
        textStyle: { color: cssVar('--text'), fontSize: 12 },
        valueFormatter: (v: unknown) => (typeof v === 'number' ? fmtVal(v) : String(v ?? '')),
        axisPointer: { type: (t === 'bar' ? 'shadow' : 'line') as 'shadow' | 'line', lineStyle: { color: border }, shadowStyle: { color: 'rgba(127,127,127,0.08)' } },
      };
      const legend = series.length > 1 || t === 'pie' ? { top: 0, left: 0, icon: 'roundRect', itemWidth: 10, itemHeight: 10, textStyle: { color: text, fontSize: 11 } } : undefined;
      if (t === 'pie') {
        const s = series[0];
        return {
          color: pal,
          tooltip,
          legend: { ...legend, type: 'scroll' },
          series: [
            {
              type: 'pie',
              radius: ['48%', '72%'],
              center: ['50%', '56%'],
              itemStyle: { borderColor: cssVar('--surface'), borderWidth: 2, borderRadius: 4 },
              label: { color: text, fontSize: 11, formatter: '{b}' },
              data: categories.map((name, i) => ({ name, value: s?.values[i] ?? 0 })),
            },
          ],
        };
      }
      const valueAxis = {
        type: 'value' as const,
        axisLabel: { color: text, fontSize: 10.5, formatter: (v: number) => fmtVal(v) },
        splitLine: { lineStyle: { color: border } },
        axisLine: { show: false },
        scale: t === 'scatter',
      };
      const catAxis = {
        type: 'category' as const,
        data: categories,
        axisLabel: { color: text, fontSize: 10.5 },
        axisLine: { lineStyle: { color: border } },
        axisTick: { show: false },
        boundaryGap: t === 'bar',
      };
      const horizontal = c.options.horizontal && t === 'bar';
      return {
        color: pal,
        animationDuration: 400,
        tooltip,
        legend,
        // Line/area charts put the last category label on the right edge; leave room for half of it.
        grid: { left: 8, right: horizontal ? 28 : t === 'bar' ? 14 : Math.max(14, 3.2 * (categories.at(-1)?.length ?? 0)), top: legend ? 28 : 10, bottom: 4, containLabel: true },
        xAxis: horizontal ? valueAxis : t === 'scatter' ? { ...valueAxis, scale: true } : catAxis,
        yAxis: horizontal ? { ...catAxis, inverse: true } : valueAxis,
        series:
          t === 'scatter'
            ? series.slice(1).map((s) => ({ type: 'scatter', name: s.name, symbolSize: 9, data: s.values.map((v, i) => [series[0].values[i], v]) }))
            : series.map((s) => ({
                type: t === 'area' ? 'line' : t,
                name: s.name,
                data: s.values,
                stack: c.options.stacked ? 'total' : undefined,
                smooth: false,
                symbol: 'circle',
                symbolSize: 6,
                showSymbol: categories.length <= 16,
                lineStyle: { width: 2 },
                barMaxWidth: 28,
                itemStyle: t === 'bar' ? { borderRadius: horizontal ? [0, 4, 4, 0] : [4, 4, 0, 0] } : undefined,
                areaStyle: t === 'area' ? { opacity: c.options.stacked ? 0.5 : 0.15 } : undefined,
                emphasis: { focus: 'series' },
              })),
      } as EChartsOption;
    },
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [d.cells, JSON.stringify(c.options)],
  );
  if (d.error) return <div className="card-error">{d.error}</div>;
  return <EChart option={option} testId="chart" onClick={(p) => pickChartPoint(c, d.cells, p)} />;
}

/** Highlight-to-agent: a click on a series or point selects it (with the tile). */
function pickChartPoint(c: Of<'chart'>, cells: CellData[][] | null | undefined, p: { dataIndex: number; seriesIndex: number }): void {
  if (!cells?.length) return;
  const { categories, series } = chartData(cells, c.options.seriesIn ?? 'columns', c.options.headers !== false);
  const pie = c.options.chartType === 'pie';
  const s = series[pie ? 0 : p.seriesIndex];
  if (!s) return;
  const di = typeof p.dataIndex === 'number' ? p.dataIndex : -1;
  const category = di >= 0 ? (categories[di] ?? String(di + 1)) : '';
  const v = di >= 0 ? s.values[di] : null;
  const value = v === null || v === undefined ? undefined : formatNumber(v, s.fmt);
  const label = `${s.name}${category ? ` · ${category}` : ''}`;
  // The tile's click handler runs after this one (it selects the tile); set the point after it.
  setTimeout(() =>
    setState((st) => ({ picks: { ...st.picks, chart: { kind: 'chart-point', componentId: c.id, seriesIndex: pie ? 0 : p.seriesIndex, seriesName: s.name, dataIndex: di, category, value, label } } })),
  0);
}

// ---------------- input panel ----------------
export function InputPanelWidget({ c }: { c: Of<'inputPanel'> }) {
  const refs = Array.isArray(c.binding) ? c.binding : [c.binding];
  const ranges = useRanges(refs);
  const [labels, setLabels] = useState<Record<string, { text: string; agent: boolean }>>({});
  const items = useMemo(() => {
    const out: { sheet: string; cell: CellData }[] = [];
    for (const r of ranges) {
      if (!r.binding || !r.cells) continue;
      const rng = parseRange(r.binding.range)!;
      const twoCol = rng.end.col - rng.start.col === 1;
      for (const row of r.cells) {
        // A two-column range is label | value.
        if (twoCol) {
          if (row[1]) out.push({ sheet: r.binding.sheet, cell: row[1] });
        } else row.forEach((cell) => out.push({ sheet: r.binding!.sheet, cell }));
      }
    }
    return out.filter((x) => x.cell.type !== 'string' || !x.cell.formula);
  }, [ranges]);

  // Labels: explicit, else the cell to the left.
  useEffect(() => {
    let alive = true;
    (async () => {
      const out: Record<string, { text: string; agent: boolean }> = {};
      for (const [i, it] of items.entries()) {
        const k = `${it.sheet}!${it.cell.ref}`;
        if (c.options.labels?.[i]) {
          out[k] = { text: c.options.labels[i], agent: true };
          continue;
        }
        const p = parseRange(it.cell.ref)!.start;
        if (p.col > 0) {
          const left = await window.api.getCell(it.sheet, cellToRef({ row: p.row, col: p.col - 1 }));
          out[k] = { text: left.type === 'string' ? String(left.value) : k, agent: false };
        } else out[k] = { text: k, agent: false };
      }
      if (alive) setLabels(out);
    })();
    return () => {
      alive = false;
    };
  }, [items, c.options.labels]);

  return (
    <div className="inputs" data-testid="input-panel">
      {items.map((it) => (
        <InputRow
          key={`${it.sheet}!${it.cell.ref}`}
          sheet={it.sheet}
          cell={it.cell}
          label={labels[`${it.sheet}!${it.cell.ref}`] ?? { text: it.cell.ref, agent: false }}
          slider={sliderFor(c.options.sliders, it.sheet, it.cell.ref)}
        />
      ))}
    </div>
  );
}

function InputRow({ sheet, cell, label, slider }: { sheet: string; cell: CellData; label: { text: string; agent: boolean }; slider?: { min: number; max: number; step?: number } }) {
  const [draft, setDraft] = useState<string | null>(null);
  /** Slider position while dragging, until the engine's value catches up. */
  const [drag, setDrag] = useState<string | null>(null);
  const dragGen = useRef(0);
  useEffect(() => {
    if (drag !== null && typeof cell.value === 'number' && Math.abs(cell.value - Number(drag)) <= 1e-9 * Math.max(1, Math.abs(cell.value))) setDrag(null);
  }, [cell.value, drag]);
  const flashing = useFlash([addrKey(sheet, cell.ref)]);
  const inputRef = useRef<HTMLInputElement>(null);
  const ro = useReadOnly();
  const isPct = cell.formatted.endsWith('%');
  const commit = async (text: string) => {
    setDraft(null);
    if (ro) return;
    const trimmed = text.trim();
    if (trimmed === cell.formatted || trimmed === '') return;
    let input = trimmed.replace(/[$€£,]/g, '');
    if (isPct && !input.endsWith('%') && Number.isFinite(Number(input))) input = `${input}%`;
    await window.api.setCell(sheet, cell.ref, input);
  };
  return (
    <div className="input-row">
      <label title={`${sheet}!${cell.ref}`} onClick={() => selectCell({ sheet, ref: cell.ref }, { formula: cell.formula ?? null })}>
        {label.agent ? <AgentText text={label.text} what="label" /> : label.text}
      </label>
      <input
        ref={inputRef}
        type="text"
        data-testid={`input-${sheet}!${cell.ref}`}
        className={flashing ? 'flash' : ''}
        value={draft ?? cell.formatted}
        disabled={Boolean(cell.formula) || !!ro}
        title={ro?.short}
        onFocus={() => {
          selectCell({ sheet, ref: cell.ref }, { formula: cell.formula ?? null });
          setDraft(cell.formatted);
          setTimeout(() => inputRef.current?.select());
        }}
        onChange={(e) => setDraft(e.target.value)}
        onBlur={(e) => void commit(e.target.value)}
        onKeyDown={(e) => {
          if (e.key === 'Enter') (e.target as HTMLInputElement).blur();
          if (e.key === 'Escape') {
            setDraft(null);
            setTimeout(() => inputRef.current?.blur());
          }
        }}
      />
      {slider && typeof cell.value === 'number' && (
        <input
          type="range"
          min={slider.min}
          max={slider.max}
          step={slider.step ?? (slider.max - slider.min) / 100}
          value={drag ?? cell.value}
          disabled={!!ro}
          title={ro?.short}
          data-testid={`slider-${sheet}!${cell.ref}`}
          onChange={(e) => {
            const v = e.target.value;
            const g = ++dragGen.current;
            setDrag(v);
            // Normally the effect above clears the drag once the engine's value arrives; this is the fallback
            // (e.g. the edit failed), and only for the latest movement.
            void setCellLatest(sheet, cell.ref, v).then(() => setTimeout(() => dragGen.current === g && setDrag(null), 800));
          }}
        />
      )}
    </div>
  );
}

// ---------------- text / section / parity ----------------
export function renderMarkdown(md: string): ReactNode {
  const inline = (t: string) =>
    t.split(/(\*\*[^*]+\*\*|`[^`]+`|\*[^*\s][^*]*\*)/g).map((part, i) =>
      part.startsWith('**') && part.endsWith('**') ? (
        <b key={i}>{part.slice(2, -2)}</b>
      ) : part.startsWith('`') && part.endsWith('`') ? (
        <code key={i}>{part.slice(1, -1)}</code>
      ) : part.length > 2 && part.startsWith('*') && part.endsWith('*') ? (
        <i key={i}>{part.slice(1, -1)}</i>
      ) : (
        part
      ),
    );
  // Group lines into paragraphs and bullet lists.
  const out: ReactNode[] = [];
  let para: string[] = [];
  let list: string[] = [];
  const flush = () => {
    if (para.length) out.push(<p key={out.length}>{inline(para.join(' ').replace(/^#+\s*/, ''))}</p>);
    if (list.length)
      out.push(
        <ul key={out.length}>
          {list.map((l, j) => (
            <li key={j}>{inline(l)}</li>
          ))}
        </ul>,
      );
    para = [];
    list = [];
  };
  for (const line of md.split('\n')) {
    const bullet = /^\s*(?:[-*•]|\d+[.)])\s+(.*)$/.exec(line);
    if (!line.trim()) flush();
    else if (bullet) {
      if (para.length) {
        const keep = list;
        list = [];
        flush();
        list = keep;
      }
      list.push(bullet[1]);
    } else {
      if (list.length) flush();
      para.push(line.trim());
    }
  }
  flush();
  return out;
}

export function TextWidget({ c }: { c: Of<'text'> }) {
  return (
    <div className={`text-body agent-note ${c.options.tone ?? ''}`} data-testid="agent-note">
      <div className="agent-note-h" title="This note was written by Claude. It is not read from the workbook and is not checked by NextCell.">
        <span className="agent-mark">✦</span> Written by Claude · not from the workbook
      </div>
      {renderMarkdown(c.options.markdown)}
    </div>
  );
}

export function SectionWidget({ c }: { c: Of<'section'> }) {
  return (
    <div className="section" data-testid="section">
      <h2>{c.title ? <AgentText text={c.title} what="heading" /> : null}</h2>
      {c.options.subtitle && (
        <span>
          <AgentText text={c.options.subtitle} what="subtitle" />
        </span>
      )}
    </div>
  );
}

/**
 * Parity status, computed by the app from its own check of the file as opened
 * (never from anything the agent wrote). Edits made since are counted, not re-checked.
 */
export function ParityBadgeWidget() {
  const wb = useStore((s) => s.workbook);
  const [report, setReport] = useState<ParityReport | null>(null);
  const ro = wb?.readOnly?.kind;
  useEffect(() => {
    let alive = true;
    if (ro) {
      setReport(null);
      return;
    }
    void window.api.parityReport().then((r) => alive && setReport(r), () => alive && setReport(null));
    return () => {
      alive = false;
    };
  }, [wb?.id, wb?.contentHash, ro]);
  if (wb && ro)
    return (
      <div className="parity" data-testid="parity-badge">
        <div className="parity-head">
          <span className="status-pill" data-testid="parity-pill">
            {ro === 'loading' ? 'verifying…' : 'not checked'}
          </span>
        </div>
        <div className="parity-list">
          <span data-testid="parity-summary">
            {ro === 'loading' ? "Checking every formula against the values saved in the file once the workbook has loaded." : 'This workbook is too large to recalculate in NextCell, so its formulas are not checked.'}
          </span>
        </div>
      </div>
    );
  if (!report || !wb) return null;
  if (report.basis === 'new')
    return (
      <div className="parity" data-testid="parity-badge">
        <div className="parity-head">
          <span className="status-pill" data-testid="parity-pill">New workbook</span>
        </div>
        <div className="parity-list">
          <span data-testid="parity-summary">Nothing to check against: a new workbook has no saved values. Save it and NextCell checks its formulas against the saved file.</span>
        </div>
      </div>
    );
  const edited = wb.editedCells;
  const total = report.totalFormulaCells || 1;
  const pct = (report.counts.match / total) * 100;
  const segs: [string, number, string][] = [
    ['match', report.counts.match, 'var(--pos)'],
    ['volatile', report.counts.volatile, 'var(--s1)'],
    ['unsupported', report.counts['unsupported-fn'], 'var(--warn)'],
    ['mismatch', report.counts.mismatch, 'var(--neg)'],
    ['no cache', report.counts['no-cache'] + report.counts['external-link'], 'var(--muted)'],
  ];
  const fake = wb.coreKind === 'fake';
  const pill = fake ? 'TEST DATA' : report.issues.length ? `⚠ ${report.issues.length} to review` : edited ? '✓ Matched as opened' : '✓ Matches saved values';
  return (
    <div className="parity" data-testid="parity-badge">
      <div className="parity-head">
        <span className="parity-pct num">{pct.toFixed(1)}%</span>
        <span className={`status-pill ${fake ? 'bad' : report.issues.length ? 'warn' : 'good'}`} data-testid="parity-pill">
          {pill}
        </span>
      </div>
      <div className="parity-bar" title="Formula cells by parity status">
        {segs.filter(([, n]) => n > 0).map(([k, n, col]) => (
          <div key={k} style={{ width: `${(n / total) * 100}%`, background: col }} title={`${k}: ${n}`} />
        ))}
      </div>
      <div className="parity-list">
        <span data-testid="parity-summary">
          {report.counts.match} of {report.totalFormulaCells} formulas recompute to the values saved in the file, as opened.
        </span>
        {edited > 0 && (
          <span className="parity-edited" data-testid="parity-edited">
            Checked as opened; {edited} {edited === 1 ? 'cell' : 'cells'} edited since (not re-checked).
          </span>
        )}
        {report.issues.slice(0, 4).map((i) => (
          <span key={`${i.sheet}!${i.ref}`} className="parity-issue">
            <span className="lk" onClick={() => selectCell({ sheet: i.sheet, ref: i.ref }, { reveal: true, formula: i.formula })}>
              {i.sheet}!{i.ref}
            </span>{' '}
            {i.status.replace('-fn', '')}
            {i.detail ? ` · ${i.detail}` : ''}
          </span>
        ))}
      </div>
    </div>
  );
}

export function renderWidget(c: ComponentSpec): ReactNode {
  switch (c.type) {
    case 'kpi':
      return <KpiWidget c={c} />;
    case 'table':
      return <TableWidget c={c} />;
    case 'chart':
      return <ChartWidget c={c} />;
    case 'inputPanel':
      return <InputPanelWidget c={c} />;
    case 'sheetView':
      return <SheetViewWidget c={c} />;
    case 'text':
      return <TextWidget c={c} />;
    case 'parityBadge':
      return <ParityBadgeWidget />;
    case 'section':
      return <SectionWidget c={c} />;
  }
}
