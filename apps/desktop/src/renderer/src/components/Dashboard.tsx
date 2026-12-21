import { useEffect, useMemo, useRef, useState } from 'react';
import { GridLayout, useContainerWidth, type Layout } from 'react-grid-layout';
import 'react-grid-layout/css/styles.css';
import { componentRefs, GRID_COLS, ROW_HEIGHT, type ComponentSpec, type LayoutItem } from '@shared/spec';
import { getState, setState, useStore } from '../store';
import { intersects, pickComponent, pickComponents } from '../lib/selection';
import { AgentText, renderWidget, SourceLink } from './widgets';
import { useRange } from '../lib/useCells';

const DEFAULT_TITLES: Record<ComponentSpec['type'], string> = {
  kpi: 'Metric',
  table: 'Table',
  chart: 'Chart',
  inputPanel: 'Inputs',
  sheetView: 'Sheet',
  text: 'Notes',
  parityBadge: 'Formula parity',
  section: '',
};

/**
 * Shown on every bound tile while the file is marked changed: each reference
 * and the text next to it in the file as it is now, so the user can see
 * whether "Total NAV" still points at the NAV.
 */
function BindingCheck({ refs }: { refs: string[] }) {
  const hash = useStore((s) => s.workbook?.contentHash);
  const key = refs.join('\u0001');
  const [labels, setLabels] = useState<string[] | null>(null);
  const [open, setOpen] = useState(false);
  useEffect(() => {
    let alive = true;
    void Promise.all(refs.map((r) => window.api.bindingLabel(r).catch((e: Error) => `cannot read (${e.message.replace(/^Error invoking remote method '[^']+': (Error: )?/, '')})`))).then(
      (l) => alive && setLabels(l),
    );
    return () => {
      alive = false;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [key, hash]);
  return (
    <div
      className={`binding-check${open ? ' open' : ''}`}
      data-testid="binding-check"
      title={`Bound to ${refs.map((r, i) => `${r} ${labels ? labels[i] : ''}`).join('; ')}${open ? '' : ' (click to expand)'}`}
      onMouseDown={(e) => e.stopPropagation()}
      onClick={() => setOpen((o) => !o)}
    >
      <span className="binding-check-h">Check: bound to</span>
      {refs.map((r, i) => (
        <div key={r} className="binding-check-row" data-ref={r}>
          <code>{r}</code> <span className="binding-check-label">{labels ? labels[i] : '…'}</span>
        </div>
      ))}
    </div>
  );
}

/** Highlight-to-agent: click selects a tile, Shift/Cmd-click adds; a tool call that changed it pulses it. */
function usePick(id: string): { picked: boolean; pulsing: boolean; onClick: (e: React.MouseEvent) => void } {
  const picked = useStore((s) => s.picks.components.includes(id));
  const pulse = useStore((s) => s.pulse);
  const [pulsing, setPulsing] = useState(false);
  useEffect(() => {
    if (pulse.key !== `c:${id}`) return;
    setPulsing(false);
    const raf = requestAnimationFrame(() => setPulsing(true));
    const t = setTimeout(() => setPulsing(false), 1500);
    return () => {
      cancelAnimationFrame(raf);
      clearTimeout(t);
    };
  }, [pulse.nonce, pulse.key, id]);
  const onClick = (e: React.MouseEvent) => {
    const el = e.target as HTMLElement;
    if (el.closest('button, input, select, textarea, a, .card-src, .react-resizable-handle')) return;
    const additive = e.shiftKey || e.metaKey;
    // A click inside a chart also picks the series/point (ChartWidget sets it right after this).
    if (el.closest('[data-testid="chart"]'))
      setState((s) => ({ picks: { ...s.picks, chart: null, range: additive ? s.picks.range : null, components: additive ? (s.picks.components.includes(id) ? s.picks.components : [...s.picks.components, id]) : [id] } }));
    else setState((s) => ({ picks: pickComponent(s.picks, id, additive) }));
  };
  return { picked, pulsing, onClick };
}

function Frame({ c, fresh }: { c: ComponentSpec; fresh: boolean }) {
  const pick = usePick(c.id);
  const bound = useRange(typeof c.binding === 'string' ? c.binding : null);
  const stale = useStore((s) => Boolean(s.workbook?.stale));
  const hasStyles = useStore((s) => s.workbook?.styles ?? false);
  const refs = stale ? componentRefs(c) : [];
  if (c.type === 'section')
    return (
      <div className={`card bare ${fresh ? 'newcomp' : ''} ${pick.picked ? 'picked' : ''} ${pick.pulsing ? 'pulse' : ''}`} data-testid={`comp-${c.id}`} data-type={c.type} data-picked={pick.picked ? '1' : undefined} onClick={pick.onClick}>
        <div className="card-head" style={{ height: '100%', padding: 0, alignItems: 'stretch' }}>
          <div style={{ flex: 1 }}>{renderWidget(c)}</div>
        </div>
      </div>
    );
  return (
    <div className={`card ${fresh ? 'newcomp' : ''} ${pick.picked ? 'picked' : ''} ${pick.pulsing ? 'pulse' : ''}`} data-testid={`comp-${c.id}`} data-type={c.type} data-picked={pick.picked ? '1' : undefined} onClick={pick.onClick}>
      <div className="card-head">
        <span className="card-title">{c.title ? <AgentText text={c.title} what="title" /> : DEFAULT_TITLES[c.type]}</span>
        {bound.binding && <SourceLink sheet={bound.binding.sheet} range={bound.binding.range} />}
        {c.type === 'table' && hasStyles && (
          <button
            className="chip-btn card-style"
            data-testid="table-style-toggle"
            data-style={c.options.style ?? 'workbook'}
            title={c.options.style === 'app' ? 'Show the source cells’ fills, colours and bold' : 'Show this table in the app’s plain style'}
            onMouseDown={(e) => e.stopPropagation()}
            onClick={() => void window.api.updateComponent(c.id, { options: { style: c.options.style === 'app' ? 'workbook' : 'app' } })}
          >
            {c.options.style === 'app' ? 'App style' : 'Workbook style'}
          </button>
        )}
        <button
          className="iconbtn card-menu"
          title="Remove"
          onMouseDown={(e) => e.stopPropagation()}
          onClick={() => void window.api.removeComponent(c.id)}
          aria-label={`Remove ${c.title}`}
        >
          <svg width="12" height="12" viewBox="0 0 12 12"><path d="M3 3l6 6M9 3l-6 6" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" /></svg>
        </button>
      </div>
      {refs.length > 0 && <BindingCheck refs={refs} />}
      <div className="card-body" onMouseDown={(e) => e.stopPropagation()}>
        {renderWidget(c)}
      </div>
    </div>
  );
}

export function Dashboard() {
  const spec = useStore((s) => s.spec);
  // The width hook must mount together with its container, so split here.
  return spec ? <DashboardInner /> : null;
}

function DashboardInner() {
  const spec = useStore((s) => s.spec);
  const agentRunning = useStore((s) => s.agent.state === 'running' || s.agent.state === 'starting');
  const { width, containerRef, mounted } = useContainerWidth({ initialWidth: 1000 });
  const seen = useRef(new Set<string>());
  const [marquee, setMarquee] = useState<{ left: number; top: number; width: number; height: number } | null>(null);
  const layout = useMemo<Layout>(
    () =>
      (spec?.layout ?? []).map((l) => {
        const type = spec?.components.find((c) => c.id === l.id)?.type;
        return { i: l.id, x: l.x, y: l.y, w: l.w, h: l.h, minW: type === 'kpi' ? 2 : 2, minH: type === 'section' ? 1 : 2 };
      }),
    [spec],
  );
  if (!spec) return null;
  /** Marquee: drag on empty dashboard space to select the tiles it touches. */
  const onMarqueeDown = (e: React.MouseEvent<HTMLDivElement>) => {
    if (e.button !== 0) return;
    const el = e.target as HTMLElement;
    if (el.closest('.card, button, input, select, textarea, a, .react-resizable-handle')) return;
    const host = e.currentTarget;
    const box = host.getBoundingClientRect();
    const x0 = e.clientX;
    const y0 = e.clientY;
    const additive = e.shiftKey || e.metaKey;
    let moved = false;
    const draw = (x: number, y: number) => {
      const r = { left: Math.min(x0, x), top: Math.min(y0, y), right: Math.max(x0, x), bottom: Math.max(y0, y) };
      setMarquee({ left: r.left - box.left + host.scrollLeft, top: r.top - box.top + host.scrollTop, width: r.right - r.left, height: r.bottom - r.top });
      return r;
    };
    const move = (ev: MouseEvent) => {
      if (!moved && Math.abs(ev.clientX - x0) + Math.abs(ev.clientY - y0) < 5) return;
      moved = true;
      ev.preventDefault();
      draw(ev.clientX, ev.clientY);
    };
    const up = (ev: MouseEvent) => {
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      setMarquee(null);
      if (!moved) {
        if (!additive) setState((s) => ({ picks: { ...s.picks, components: [], chart: null } }));
        return;
      }
      const r = draw(ev.clientX, ev.clientY);
      setMarquee(null);
      const ids = [...host.querySelectorAll<HTMLElement>('[data-testid^="comp-"]')]
        .filter((n) => intersects(r, n.getBoundingClientRect()))
        .map((n) => n.dataset.testid!.slice(5));
      setState({ picks: pickComponents(getState().picks, ids, additive) });
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  };
  const persist = (next: Layout) => {
    const items: LayoutItem[] = next.map((l) => ({ id: l.i, x: l.x, y: l.y, w: l.w, h: l.h }));
    void window.api.updateLayout(items);
  };
  return (
    <div className="dash dash-select-wrap" data-testid="dashboard" onMouseDown={onMarqueeDown}>
      {marquee && <div className="marquee" data-testid="marquee" style={marquee} />}
      <div className="dash-head">
        <span className="dash-title" data-testid="dash-title">{spec.title}</span>
        <span className="dash-sub">
          {spec.components.length} components · drag headers to move, corners to resize · <span className="agent-mark">✦</span> marks text written by Claude; numbers come from cells
        </span>
      </div>
      {spec.components.length === 0 && (
        <div className="dash-empty">
          {agentRunning ? (
            <>
              <div className="spinner" style={{ width: 22, height: 22, borderWidth: 2 }} />
              <div>Claude is reading the workbook and laying out your dashboard…</div>
            </>
          ) : (
            <div>No components yet. Ask Claude in the side panel to build a dashboard, or open a sheet tab above.</div>
          )}
        </div>
      )}
      <div ref={containerRef}>
        {mounted && (
          <GridLayout
            width={width}
            layout={layout}
            gridConfig={{ cols: GRID_COLS, rowHeight: ROW_HEIGHT, margin: [12, 12], containerPadding: [0, 0] }}
            dragConfig={{ enabled: true, handle: '.card-head' }}
            resizeConfig={{ enabled: true, handles: ['se'] }}
            onDragStop={(l) => persist(l)}
            onResizeStop={(l) => persist(l)}
          >
            {spec.components.map((c) => {
              const fresh = !seen.current.has(c.id);
              seen.current.add(c.id);
              return (
                <div key={c.id}>
                  <Frame c={c} fresh={fresh} />
                </div>
              );
            })}
          </GridLayout>
        )}
      </div>
    </div>
  );
}
