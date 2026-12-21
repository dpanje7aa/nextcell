import { useEffect, useLayoutEffect, useRef, useState, type MouseEvent as ReactMouseEvent } from 'react';
import { addrKey } from '@shared/a1';
import { applyAgentEvent, getState, setState, useReadOnly, useStore } from './store';
import { Dashboard } from './components/Dashboard';
import { FormulaBar } from './components/FormulaBar';
import { SidePanel } from './components/SidePanel';
import { WorkbookGrid } from './components/WorkbookGrid';
import { AgentLayer } from './components/SelectionLayer';
import { BuildModals, DraftBar, FileState, NewWorkbookButton, SaveButton, useDraftCells, useSheetView, useTabSheets } from './components/Build';

const Logo = () => (
  <span className="brand-mark">
    <svg viewBox="0 0 48 48" width="13" height="13" role="img" aria-label="NextCell"><rect x="1.5" y="1.5" width="9" height="9" rx="2.5" fill="#FFFFFF" /><rect x="1.5" y="13.5" width="9" height="9" rx="2.5" fill="#FFFFFF" /><rect x="1.5" y="25.5" width="9" height="9" rx="2.5" fill="#FFFFFF" /><rect x="1.5" y="37.5" width="9" height="9" rx="2.5" fill="#FFFFFF" /><rect x="13.5" y="13.5" width="9" height="9" rx="2.5" fill="#FFFFFF" /><rect x="25.5" y="25.5" width="9" height="9" rx="2.5" fill="#3D7BFF" /><rect x="37.5" y="1.5" width="9" height="9" rx="2.5" fill="#FFFFFF" /><rect x="37.5" y="13.5" width="9" height="9" rx="2.5" fill="#FFFFFF" /><rect x="37.5" y="25.5" width="9" height="9" rx="2.5" fill="#FFFFFF" /><rect x="37.5" y="37.5" width="9" height="9" rx="2.5" fill="#FFFFFF" /></svg>
  </span>
);

/** Workbook colours (default) or the app's theme for sheet views; remembered across launches. */
export function SheetColorsToggle() {
  const colors = useStore((s) => s.sheetColors);
  const styles = useStore((s) => s.workbook?.styles ?? false);
  if (!styles) return null;
  const set = (v: 'workbook' | 'app') => {
    localStorage.setItem('sheetColors', v);
    setState({ sheetColors: v });
  };
  return (
    <span className="colors-toggle" data-testid="sheet-colors-toggle" onMouseDown={(e) => e.stopPropagation()}>
      <button className={colors === 'workbook' ? 'on' : ''} onClick={() => set('workbook')} data-testid="sheet-colors-workbook" title="Show the workbook's own fills, fonts, borders and conditional formats">
        Workbook colours
      </button>
      <button className={colors === 'app' ? 'on' : ''} onClick={() => set('app')} data-testid="sheet-colors-app" title="Show sheets in NextCell's light or dark theme">
        NextCell theme
      </button>
    </span>
  );
}

function SheetTab({ sheet }: { sheet: string }) {
  // Draft-aware (components/Build.tsx): the agent's unaccepted changes, highlighted, or the accepted sheet.
  const d = useSheetView(sheet);
  const draftCells = useDraftCells(sheet, d.view);
  return (
    <div className="sheet-full">
      <div className="card">
        <div className="card-head" style={{ cursor: 'default' }}>
          <span className="card-title">{sheet}</span>
          {d.toggle}
          <SheetColorsToggle />
          {d.binding && <span className="card-src">{d.binding.range}</span>}
        </div>
        <div className="card-body">
          {d.error && <div className="card-error">{d.error}</div>}
          {d.binding && <WorkbookGrid key={d.view ?? 'accepted'} testId="sheet-tab-grid" sheet={d.binding.sheet} range={d.binding.range} view={d.view} draftCells={draftCells} />}
        </div>
      </div>
    </div>
  );
}

function DropZone() {
  const [over, setOver] = useState(false);
  const loading = useStore((s) => s.loading);
  const error = useStore((s) => s.openError);
  const status = useStore((s) => s.loadStatus);
  return (
    <div className="drop">
      <div
        className={`drop-card ${over ? 'over' : ''}`}
        data-testid="dropzone"
        onDragOver={(e) => {
          e.preventDefault();
          setOver(true);
        }}
        onDragLeave={() => setOver(false)}
        onDrop={() => setOver(false)}
      >
        <div className="drop-icon">
          <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round">
            <rect x="3" y="3" width="18" height="18" rx="3" />
            <path d="M3 9h18M9 3v18" />
          </svg>
        </div>
        <h1>Drop an Excel workbook</h1>
        <p>
          Claude reads it, recomputes every formula and checks it against the values saved in the file, and builds a live dashboard you can rearrange. Your numbers stay on this Mac; formulas stay editable.
        </p>
        <button className="btn primary" onClick={() => void openDialog()} disabled={loading} data-testid="open-button">
          {loading ? 'Opening…' : 'Choose workbook…'}
        </button>{' '}
        <NewWorkbookButton />
        {status && (
          <p className="drop-progress" data-testid="drop-progress">
            <span className="spinner" /> Opening {status.fileName} · {status.label} (step {status.step} of {status.steps})
          </p>
        )}
        {error && (
          <p className="open-error" data-testid="open-error">
            {error}
          </p>
        )}
      </div>
    </div>
  );
}

const cleanIpcError = (e: unknown) => (e as Error).message.replace(/^Error invoking remote method '[^']+': (\w*Error: )?/, '');

/** An open failure while another workbook stays open (e.g. the engine crashed on the new file). */
function ErrorBanner() {
  const error = useStore((s) => s.openError);
  if (!error) return null;
  return (
    <div className="error-banner" role="alert" data-testid="open-error">
      <span className="error-banner-icon">!</span>
      <span className="error-banner-text">{error}</span>
      <button className="iconbtn" title="Dismiss" onClick={() => setState({ openError: null })} data-testid="open-error-dismiss">
        ×
      </button>
    </div>
  );
}

/** Opens in flight: a later open cancels an earlier one, whose call then settles first. */
let opening = 0;
async function runOpen(fn: () => Promise<unknown>) {
  opening++;
  setState({ loading: true, openError: null });
  try {
    await fn();
  } catch (e) {
    setState({ openError: cleanIpcError(e) });
  } finally {
    opening--;
    setState({ loading: opening > 0 });
  }
}
const openDialog = () => runOpen(() => window.api.openDialog());
const openPath = (path: string) => runOpen(() => window.api.openPath(path));

/**
 * Opening progress. While the file's saved values are shown read-only: the step in plain words.
 * When it is too large to recalculate: why it stays read-only. While another file opens over the
 * one on screen: which file and how far.
 */
function LoadBanner() {
  const wb = useStore((s) => s.workbook);
  const st = useStore((s) => s.loadStatus);
  const ro = wb?.readOnly;
  if (ro?.kind === 'too-large')
    return (
      <div className="load-banner too-large" role="status" data-testid="load-banner" data-state="too-large">
        <b>Read-only</b>
        <span data-testid="load-banner-text">{ro.reason}</span>
      </div>
    );
  const step = st ? `${st.label} (step ${st.step} of ${st.steps})` : null;
  if (ro?.kind === 'loading' && (!st || st.path === wb?.path))
    return (
      <div className="load-banner" role="status" data-testid="load-banner" data-state="loading" title={ro.reason}>
        <span className="spinner" />
        <b>Showing saved values</b>
        <span data-testid="load-banner-text">· {step ?? 'loading'}</span>
        <span className="load-banner-note">Read-only until loaded</span>
      </div>
    );
  if (st)
    return (
      <div className="load-banner" role="status" data-testid="load-banner" data-state="opening">
        <span className="spinner" />
        <b>Opening {st.fileName}</b>
        <span data-testid="load-banner-text">· {step}</span>
      </div>
    );
  return null;
}

/** Allow stays inert this long after a request appears, so a click or key aimed at something else cannot approve it. */
const ARM_MS = 400;

/**
 * Approval for Claude's set_cell requests, one at a time in arrival order.
 * Nothing is focused by default (a chat Enter/Space cannot approve), key
 * presses that started before the dialog appeared are swallowed, and Allow
 * ignores activation for the first moments.
 */
function ConfirmDialog() {
  const queue = useStore((s) => s.confirms);
  const req = queue[0];
  const box = useRef<HTMLDivElement>(null);
  const shownAt = useRef(0);
  /** Key codes pressed down while this request was showing. */
  const fresh = useRef(new Set<string>());
  /** An Enter/Space pressed while this request was showing (keyboard activation must come from one). */
  const freshActivation = useRef(false);
  const [armed, setArmed] = useState(false);

  const answer = (id: string, ok: boolean) => {
    window.api.respondConfirm(id, ok);
    setState((s) => ({ confirms: s.confirms.filter((c) => c.id !== id) }));
  };

  useEffect(() => {
    if (!req) return;
    shownAt.current = performance.now();
    fresh.current = new Set();
    freshActivation.current = false;
    setArmed(false);
    // Take focus from wherever it was (e.g. the chat box) without focusing a button.
    (document.activeElement as HTMLElement | null)?.blur?.();
    box.current?.focus();
    const t = setTimeout(() => setArmed(true), ARM_MS);
    const swallow = (e: KeyboardEvent) => {
      e.preventDefault();
      e.stopImmediatePropagation();
    };
    const down = (e: KeyboardEvent) => {
      // Auto-repeat of a key held down since before the dialog, or an event stamped earlier.
      if (e.timeStamp < shownAt.current || (e.repeat && !fresh.current.has(e.code))) return swallow(e);
      fresh.current.add(e.code);
      if (e.key === 'Enter' || e.key === ' ') freshActivation.current = true;
      if (e.key === 'Escape') {
        swallow(e);
        answer(req.id, false);
      }
    };
    const up = (e: KeyboardEvent) => {
      // Space activates a button on keyup: a Space that went down before the dialog must not.
      if (!fresh.current.has(e.code)) return swallow(e);
    };
    const press = (e: KeyboardEvent) => {
      if (e.timeStamp < shownAt.current) swallow(e);
    };
    window.addEventListener('keydown', down, true);
    window.addEventListener('keyup', up, true);
    window.addEventListener('keypress', press, true);
    return () => {
      clearTimeout(t);
      window.removeEventListener('keydown', down, true);
      window.removeEventListener('keyup', up, true);
      window.removeEventListener('keypress', press, true);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [req?.id]);

  if (!req) return null;
  const allow = (e: ReactMouseEvent) => {
    if (performance.now() - shownAt.current < ARM_MS) return;
    // detail 0 = activated from the keyboard: only by a key pressed while this request showed.
    if (e.detail === 0 && !freshActivation.current) return;
    answer(req.id, true);
  };
  const isFormula = req.input.trim().startsWith('=');
  return (
    <div className="modal-back">
      <div className="modal confirm" role="alertdialog" aria-modal="true" aria-labelledby="confirm-title" data-testid="confirm-dialog" ref={box} tabIndex={-1}>
        <div className="confirm-top">
          <h3 id="confirm-title">Claude wants to change a cell</h3>
          <span className="confirm-count" data-testid="confirm-count">
            {queue.length > 1 ? `Request 1 of ${queue.length}` : 'Request 1 of 1'}
          </span>
        </div>
        <dl className="confirm-grid">
          <dt>Sheet</dt>
          <dd data-testid="confirm-sheet">{req.sheet}</dd>
          <dt>Cell</dt>
          <dd data-testid="confirm-cell" className="num">{req.ref}</dd>
          <dt>Now</dt>
          <dd data-testid="confirm-current">
            {req.current.empty ? <span className="muted">(empty)</span> : <span className="num">{req.current.formatted || '(blank)'}</span>}
            {req.current.formula && <code className="confirm-formula">{req.current.formula}</code>}
          </dd>
          <dt>New input</dt>
          <dd data-testid="confirm-input">
            <code className={`confirm-new ${isFormula ? 'formula' : ''}`}>{req.input === '' ? '(clear the cell)' : req.input}</code>
            {req.current.formula && !isFormula && <span className="confirm-warn">replaces the formula with a fixed value</span>}
          </dd>
        </dl>
        <p className="confirm-note">You can undo an allowed change afterwards (⌘Z). Escape declines.</p>
        <div className="modal-actions">
          <button className="btn" onClick={() => answer(req.id, false)} data-testid="confirm-deny">
            Don't allow
          </button>
          <button className="btn primary" onClick={allow} data-testid="confirm-allow" aria-disabled={!armed} data-armed={armed}>
            Allow change
          </button>
        </div>
      </div>
    </div>
  );
}

/** Unmissable whenever the fake (test) core serves canned numbers. */
function TestDataBanner() {
  const workbook = useStore((s) => s.workbook);
  if (!workbook || workbook.coreKind !== 'fake') return null;
  return (
    <div className="test-data-banner" role="alert" data-testid="test-data-banner">
      <b>TEST DATA</b>
      <span>
        These numbers are canned test values from NextCell's built-in fake engine (CALC_CORE=fake). They do not come from {workbook.fileName}. Do not use them for decisions.
      </span>
    </div>
  );
}

/** The file at this path changed since the saved dashboard and conversation were made. */
function StaleBanner() {
  const stale = useStore((s) => s.workbook?.stale);
  const ro = useReadOnly();
  const [busy, setBusy] = useState(false);
  if (!stale) return null;
  const choose = async (choice: 'keep' | 'rebuild') => {
    setBusy(true);
    try {
      await window.api.resolveStale(choice);
    } finally {
      setBusy(false);
    }
  };
  return (
    <div className="stale-banner" role="alert" data-testid="stale-banner" data-reason={stale.reason}>
      <div className="stale-text">
        <b>{stale.reason === 'changed' ? 'This file has changed since this dashboard was built.' : 'This dashboard was saved before NextCell recorded file contents, so it cannot tell whether the file changed.'}</b>
        <span>
          Tiles may now point at the wrong cells. Each tile shows the labels next to its cells in the file as it is now; check them before relying on a number.
          {stale.hadSession ? ' The earlier Claude conversation will not be resumed.' : ''}
        </span>
      </div>
      <div className="stale-actions">
        <button className="btn primary" disabled={busy || !!ro} title={ro?.short} onClick={() => void choose('rebuild')} data-testid="stale-rebuild">
          Rebuild with Claude
        </button>
        <button className="btn" disabled={busy} onClick={() => void choose('keep')} data-testid="stale-keep">
          Keep this dashboard
        </button>
      </div>
    </div>
  );
}

export function App() {
  const workbook = useStore((s) => s.workbook);
  const view = useStore((s) => s.view);
  const theme = useStore((s) => s.theme);
  const history = useStore((s) => s.history);
  const agent = useStore((s) => s.agent);
  const [dragging, setDragging] = useState(false);
  const tabsRef = useRef<HTMLDivElement>(null);
  const tabSheets = useTabSheets();

  // Keep the active sheet tab visible when the tab strip scrolls (many sheets).
  useEffect(() => {
    tabsRef.current?.querySelector('.tab.active')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }, [view]);

  // Layout effect: the theme vars must be in place before charts re-read them.
  useLayoutEffect(() => {
    document.documentElement.dataset.theme = theme;
    localStorage.setItem('theme', theme);
    window.api.setTheme(theme);
  }, [theme]);

  useEffect(() => {
    const offs = [
      // A successful open clears any earlier open/engine error; losing the workbook keeps it.
      // The same workbook re-announced (e.g. the stale banner answered) keeps the view and chat.
      window.api.on('workbook', (w) =>
        setState((s) =>
          // (A save changes the content hash of the same in-memory workbook: also keep the view.
          // The loaded workbook taking the place of its read-only preview keeps it too.)
          w && s.workbook && (w.id === s.workbook.id || (s.workbook.readOnly?.kind === 'loading' && w.path === s.workbook.path && w.contentHash === s.workbook.contentHash))
            ? { workbook: w }
            : { workbook: w, view: { kind: 'dashboard' }, selection: null, chat: [], openError: w ? null : s.openError },
        ),
      ),
      window.api.on('load-progress', (loadStatus) => setState({ loadStatus })),
      window.api.on('spec', (spec) => setState({ spec })),
      window.api.on('history', (history) => setState({ history })),
      window.api.on('agent-status', (agent) => setState({ agent })),
      window.api.on('agent-event', (e) => applyAgentEvent(e)),
      window.api.on('confirm', (req) => setState((s) => ({ confirms: s.confirms.some((c) => c.id === req.id) ? s.confirms : [...s.confirms, req] }))),
      window.api.on('confirm-closed', (ev) => setState((s) => ({ confirms: s.confirms.filter((c) => !ev.ids.includes(c.id)) }))),
      window.api.on('engine-error', (message) => setState({ openError: message })),
      window.api.on('cells', (p) =>
        setState((s) => ({
          revision: p.revision,
          workbook: s.workbook ? { ...s.workbook, editedCells: p.editedCells } : s.workbook,
          flash: { keys: new Set(p.changed.map((a) => addrKey(a.sheet, a.ref))), nonce: s.flash.nonce + 1 },
        })),
      ),
    ];
    void window.api.getState().then(async (st) => {
      setState({ workbook: st.workbook, spec: st.spec, history: st.history, agent: st.agent, revision: st.revision, confirms: st.confirms, loadStatus: st.loadStatus });
      if (st.workbook) for (const e of await window.api.agentHistory()) applyAgentEvent(e, false);
    });
    return () => offs.forEach((o) => o());
  }, []);

  // When a workbook opens, replay any stored chat for it.
  useEffect(() => {
    if (!workbook) return;
    void window.api.agentHistory().then((events) => {
      if (getState().chat.length) return;
      events.forEach((e) => applyAgentEvent(e, false));
    });
  }, [workbook?.id]);

  // Window-level drag & drop of workbook files.
  useEffect(() => {
    const over = (e: DragEvent) => {
      if (!e.dataTransfer?.types.includes('Files')) return;
      e.preventDefault();
      setDragging(true);
    };
    const leave = (e: DragEvent) => {
      if (e.relatedTarget === null) setDragging(false);
    };
    const drop = (e: DragEvent) => {
      e.preventDefault();
      setDragging(false);
      const f = e.dataTransfer?.files?.[0];
      if (!f) return;
      const p = window.api.getPathForFile(f);
      if (!/\.(xlsx|xlsm|xls|xlsb)$/i.test(p)) {
        setState({ openError: `${f.name} is not an Excel workbook` });
        return;
      }
      void openPath(p);
    };
    window.addEventListener('dragover', over);
    window.addEventListener('dragleave', leave);
    window.addEventListener('drop', drop);
    return () => {
      window.removeEventListener('dragover', over);
      window.removeEventListener('dragleave', leave);
      window.removeEventListener('drop', drop);
    };
  }, []);

  // Undo/redo shortcuts (outside text fields).
  useEffect(() => {
    const key = (e: KeyboardEvent) => {
      const el = e.target as HTMLElement;
      if (el.closest('input, textarea, .cm-editor')) return;
      if (e.metaKey && e.key.toLowerCase() === 'z') {
        e.preventDefault();
        void (e.shiftKey ? window.api.redo() : window.api.undo());
      }
    };
    window.addEventListener('keydown', key);
    return () => window.removeEventListener('keydown', key);
  }, []);

  return (
    <div className={`app ${workbook?.coreKind === 'fake' ? 'test-data' : ''}`} data-testid="app">
      <TestDataBanner />
      <header className="titlebar">
        <div className="brand">
          <Logo />
          <span>NextCell</span>
          {workbook && <span className="crumb" title={workbook.path}>/ {workbook.fileName}</span>}
          <FileState />
        </div>
        {workbook && (
          <div className="tabs sheet-tabs" data-testid="view-tabs" ref={tabsRef}>
            <button className={`tab ${view.kind === 'dashboard' ? 'active' : ''}`} onClick={() => setState({ view: { kind: 'dashboard' } })} data-testid="tab-dashboard">
              Dashboard
            </button>
            {tabSheets.map((s) => (
              <button
                key={s.name}
                className={`tab ${view.kind === 'sheet' && view.sheet === s.name ? 'active' : ''} ${s.draftOnly ? 'draft-tab' : s.removed ? 'removed-tab' : s.hasDraft ? 'has-draft' : ''}`}
                title={s.draftOnly ? 'Only in the agent\'s draft (not accepted yet)' : s.removed ? 'Renamed or deleted in the agent\'s draft' : s.hasDraft ? 'Has draft changes from the agent' : undefined}
                onClick={() => setState({ view: { kind: 'sheet', sheet: s.name } })}
                data-testid={`tab-sheet-${s.name}`}
              >
                {s.name}
              </button>
            ))}
          </div>
        )}
        <div className="spacer" />
        <button className="iconbtn" disabled={!history.canUndo} title={history.undoLabel ? `Undo ${history.undoLabel}` : 'Undo'} onClick={() => void window.api.undo()} data-testid="undo">
          <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round"><path d="M5 3L2 6l3 3" /><path d="M2 6h8a4 4 0 010 8H7" /></svg>
        </button>
        <button className="iconbtn" disabled={!history.canRedo} title={history.redoLabel ? `Redo ${history.redoLabel}` : 'Redo'} onClick={() => void window.api.redo()} data-testid="redo">
          <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round"><path d="M11 3l3 3-3 3" /><path d="M14 6H6a4 4 0 000 8h3" /></svg>
        </button>
        <button className="iconbtn" title="Toggle theme" onClick={() => setState((s) => ({ theme: s.theme === 'dark' ? 'light' : 'dark' }))} data-testid="theme-toggle">
          {theme === 'dark' ? (
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round"><circle cx="8" cy="8" r="3" /><path d="M8 1v1.5M8 13.5V15M1 8h1.5M13.5 8H15M3 3l1 1M12 12l1 1M3 13l1-1M12 4l1-1" /></svg>
          ) : (
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinejoin="round"><path d="M13.5 9.5A6 6 0 016.5 2.5a6 6 0 107 7z" /></svg>
          )}
        </button>
        {workbook && <SaveButton />}
        {workbook && <NewWorkbookButton />}
        {workbook && (
          <button className="btn" onClick={() => void openDialog()} title="Open another workbook (⌘O)">
            Open…
          </button>
        )}
      </header>
      {workbook ? <FormulaBar /> : <div />}
      <div className="main" style={workbook ? undefined : { gridTemplateColumns: '1fr' }}>
        <main className="canvas" data-testid="canvas">
          {workbook && <ErrorBanner />}
          {workbook && <LoadBanner />}
          {workbook && <StaleBanner />}
          {workbook && <DraftBar />}
          {!workbook ? <DropZone /> : view.kind === 'dashboard' ? <Dashboard /> : <SheetTab key={view.sheet} sheet={view.sheet} />}
        </main>
        {workbook && <SidePanel />}
      </div>
      <footer className="statusbar">
        {workbook ? (
          <>
            <span className={workbook.coreKind === 'fake' ? 'status-test' : undefined}>
              Calc core <b data-testid="core-kind">{workbook.coreKind}</b>
              {workbook.coreKind === 'fake' ? ' · TEST DATA' : ''}
            </span>
            <span>
              {workbook.sheets.length} {workbook.sheets.length === 1 ? 'sheet' : 'sheets'} · <b>{workbook.sheets.reduce((n, s) => n + s.formulaCount, 0)}</b> formulas
            </span>
            <button className="status-link" onClick={() => setState({ rightTab: 'checks' })} title="Formulas that recompute to the values saved in the file, checked when the file was opened" data-testid="status-parity">
              {workbook.readOnly?.kind === 'loading' ? (
                <span data-testid="status-parity-verifying">Parity verifying…</span>
              ) : workbook.readOnly?.kind === 'too-large' ? (
                'Parity not checked: too large to recalculate'
              ) : workbook.parityBasis === 'new' ? (
                'New workbook: nothing to check against'
              ) : (
                <>
                  {workbook.parityBasis === 'saved' ? 'Parity of saved file' : 'Parity as opened'} <b>{(workbook.parity.total - workbook.parity.issues).toLocaleString('en-US')}/{workbook.parity.total.toLocaleString('en-US')}</b>
                </>
              )}
              {workbook.editedCells > 0 && <span data-testid="status-edited"> · {workbook.editedCells} edited since</span>}
            </button>
            {(workbook.parity.nearMatch > 0 || workbook.parity.unsupportedSheets.length > 0 || workbook.parity.caveats.length > 0) && (
              <button
                className="status-link"
                onClick={() => setState({ rightTab: 'checks' })}
                title={[
                  workbook.parity.nearMatch > 0 ? `${workbook.parity.nearMatch} near-matches: differ from the saved value only beyond 1e-12 relative` : '',
                  ...workbook.parity.unsupportedSheets.map((u) => `Sheet "${u.name}" (${u.kind}, ${u.formulaCount} formulas) is not evaluated`),
                  ...workbook.parity.caveats,
                ]
                  .filter(Boolean)
                  .join('\n')}
                data-testid="status-parity-notes"
              >
                {[
                  workbook.parity.nearMatch > 0 ? `${workbook.parity.nearMatch.toLocaleString('en-US')} near-match` : '',
                  workbook.parity.unsupportedSheets.length > 0 ? `${workbook.parity.unsupportedSheets.length} sheet${workbook.parity.unsupportedSheets.length === 1 ? '' : 's'} not evaluated` : '',
                  workbook.parity.caveats.length > 0 ? `${workbook.parity.caveats.length} caveat${workbook.parity.caveats.length === 1 ? '' : 's'}` : '',
                ]
                  .filter(Boolean)
                  .join(' · ')}
              </button>
            )}
            {workbook.vba.procedures > 0 && (
              <button className="status-link" onClick={() => setState({ rightTab: 'checks' })} title="Show VBA inventory" data-testid="status-vba">
                VBA <b>{workbook.vba.procedures}</b> procedures
              </button>
            )}
            <span style={{ flex: 1 }} />
            <span>
              Agent tools <b>{agent.mcpTransport.toUpperCase()}</b> · spent <b>${agent.totalCostUsd.toFixed(2)}</b>
            </span>
          </>
        ) : (
          <span>No workbook open</span>
        )}
      </footer>
      {dragging && <div className="drop-overlay">Drop to open</div>}
      <ConfirmDialog />
      <BuildModals />
      <AgentLayer />
    </div>
  );
}
