/**
 * Building and saving: New workbook, Save / Save a copy / Overwrite (with exactly what a save
 * would lose), the agent's draft bar and review dialog, the auto-accept toggle for new
 * workbooks, and the draft-aware sheet view.
 */
import { useEffect, useState, useSyncExternalStore, type ReactElement } from 'react';
import type { DraftReview, ResolvedBinding, SaveOutcome, SavePrepare } from '@shared/ipc';
import { getState, setState as setAppState, useStore } from '../store';
import './build.css';

// ---------------------------------------------------------------- local UI state
interface BuildUi {
  save: null | { as: boolean };
  review: boolean;
  toast: string | null;
  busy: boolean;
}
let ui: BuildUi = { save: null, review: false, toast: null, busy: false };
const subs = new Set<() => void>();
function setUi(p: Partial<BuildUi>): void {
  ui = { ...ui, ...p };
  subs.forEach((l) => l());
}
function useUi<T>(sel: (u: BuildUi) => T): T {
  return useSyncExternalStore(
    (l) => {
      subs.add(l);
      return () => subs.delete(l);
    },
    () => sel(ui),
  );
}

const cleanError = (e: unknown) => (e as Error).message.replace(/^Error invoking remote method '[^']+': (\w*Error: )?/, '');

function toast(text: string): void {
  setUi({ toast: text });
  setTimeout(() => ui.toast === text && setUi({ toast: null }), 6000);
}

export async function newWorkbook(): Promise<void> {
  setAppState({ loading: true, openError: null });
  try {
    await window.api.newWorkbook();
  } catch (e) {
    setAppState({ openError: cleanError(e) });
  } finally {
    setAppState({ loading: false });
  }
}

/** ⌘S: straight to the file NextCell itself saved, when nothing would be lost; otherwise the save dialog. */
export function startSave(as = false): void {
  if (ui.save || ui.busy) return;
  setUi({ save: { as } });
}

/** File menu commands and ⌘N / ⌘S / ⇧⌘S typed into the page. */
export function useFileCommands(): void {
  useEffect(() => {
    const run = (cmd: 'new' | 'save' | 'save-as') => {
      const wb = getState().workbook;
      if (cmd === 'new') void newWorkbook();
      else if (wb?.readOnly) toast(wb.readOnly.kind === 'loading' ? 'Saving is available once the workbook has loaded.' : 'This workbook is too large to recalculate in NextCell, so it cannot be saved from here.');
      else if (wb?.canBuild) startSave(cmd === 'save-as');
    };
    const off = window.api.on('file-command', run);
    const key = (e: KeyboardEvent) => {
      if (!e.metaKey && !e.ctrlKey) return;
      const k = e.key.toLowerCase();
      if (k === 's') {
        e.preventDefault();
        run(e.shiftKey ? 'save-as' : 'save');
      } else if (k === 'n' && !e.shiftKey) {
        e.preventDefault();
        run('new');
      }
    };
    window.addEventListener('keydown', key);
    return () => {
      off();
      window.removeEventListener('keydown', key);
    };
  }, []);
}

// ---------------------------------------------------------------- title bar pieces
export function NewWorkbookButton({ primary }: { primary?: boolean }) {
  // With a workbook on screen a new one may replace a file that is still loading (that load is cancelled).
  const loading = useStore((s) => s.loading && !s.workbook);
  return (
    <button className={`btn ${primary ? 'primary' : ''}`} onClick={() => void newWorkbook()} disabled={loading} data-testid="new-workbook" title="Start an empty workbook (⌘N)">
      New workbook
    </button>
  );
}

export function SaveButton() {
  const wb = useStore((s) => s.workbook);
  if (!wb || (!wb.canBuild && !wb.readOnly)) return null;
  if (wb.readOnly)
    return (
      <button className="btn" disabled data-testid="save-button" title={wb.readOnly.kind === 'loading' ? 'Saving is available once the workbook has loaded' : 'Too large to recalculate in NextCell: cannot be saved from here'}>
        Save
      </button>
    );
  return (
    <button className={`btn ${wb.dirty || wb.isNew ? 'primary' : ''}`} onClick={() => startSave(false)} data-testid="save-button" title="Save (⌘S) · Save As (⇧⌘S)">
      Save
    </button>
  );
}

/** Next to the file name: unsaved changes, new workbook. */
export function FileState() {
  const wb = useStore((s) => s.workbook);
  if (!wb) return null;
  return (
    <>
      {wb.isNew && <span className="build-badge" data-testid="new-badge">new, not saved</span>}
      {wb.dirty && !wb.isNew && (
        <span className="build-dirty" title="Changes that are not in a saved file" data-testid="dirty-indicator">
          ● edited
        </span>
      )}
    </>
  );
}

// ---------------------------------------------------------------- draft bar
export function DraftBar() {
  const wb = useStore((s) => s.workbook);
  const busy = useUi((u) => u.busy);
  if (!wb) return null;
  const d = wb.draft;
  const auto = wb.isNew ? (
    <label className="build-auto" title="Only you can turn this on; the agent cannot." data-testid="auto-accept">
      <input type="checkbox" checked={!!wb.autoAccept} onChange={(e) => void window.api.setAutoAccept(e.target.checked)} data-testid="auto-accept-toggle" />
      Auto-accept agent changes for this workbook
    </label>
  ) : null;
  if (!d) {
    if (!wb.isNew) return null;
    return (
      <div className={`draft-bar ${wb.autoAccept ? 'auto' : 'quiet'}`} data-testid="draft-bar-idle">
        <span className="draft-text">
          {wb.autoAccept ? <b>Auto-accept is on: the agent's changes go straight into this workbook (each is one undo step).</b> : 'Agent changes to this workbook come as a draft you review first.'}
        </span>
        <span className="spacer" />
        {auto}
      </div>
    );
  }
  const act = async (fn: () => Promise<unknown>) => {
    setUi({ busy: true });
    try {
      await fn();
    } catch (e) {
      setAppState({ openError: cleanError(e) });
    } finally {
      setUi({ busy: false });
    }
  };
  return (
    <div className="draft-bar" role="status" data-testid="draft-bar">
      <span className="draft-dot" />
      <span className="draft-text" data-testid="draft-summary">
        <b>
          Draft from the agent: {d.cells.toLocaleString('en-US')} cell{d.cells === 1 ? '' : 's'}, {d.sheets} sheet{d.sheets === 1 ? '' : 's'}
        </b>
        <span className="muted"> · not in the dashboard or saved files until you accept it · highlighted in the sheet tabs</span>
        {d.notes.length > 0 && <span className="draft-note" data-testid="draft-notes"> · {d.notes[d.notes.length - 1]}</span>}
      </span>
      <span className="spacer" />
      {auto}
      <button className="btn" disabled={busy} onClick={() => setUi({ review: true })} data-testid="draft-review">
        Review
      </button>
      <button className="btn primary" disabled={busy} onClick={() => void act(() => window.api.draftAccept())} data-testid="draft-accept-all">
        Accept all
      </button>
      <button className="btn" disabled={busy} onClick={() => void act(() => window.api.draftDiscard())} data-testid="draft-discard">
        Discard
      </button>
    </div>
  );
}

// ---------------------------------------------------------------- review dialog
function DraftReviewModal() {
  const open = useUi((u) => u.review);
  const revision = useStore((s) => s.revision);
  const [review, setReview] = useState<DraftReview | null>(null);
  const [picked, setPicked] = useState<Set<number>>(new Set());
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  useEffect(() => {
    if (!open) return;
    let alive = true;
    void window.api.draftReview().then((r) => {
      if (!alive) return;
      if (!r) return setUi({ review: false });
      setReview(r);
      setPicked((cur) => (cur.size ? new Set(r.changes.filter((c) => cur.has(c.id)).map((c) => c.id)) : new Set(r.changes.map((c) => c.id))));
    });
    return () => {
      alive = false;
    };
  }, [open, revision]);
  useEffect(() => {
    if (!open) {
      setReview(null);
      setPicked(new Set());
      setError(null);
    }
  }, [open]);
  if (!open) return null;
  const close = () => setUi({ review: false });
  const act = async (fn: () => Promise<unknown>, done = true) => {
    setBusy(true);
    setError(null);
    try {
      await fn();
      if (done) close();
    } catch (e) {
      setError(cleanError(e));
    } finally {
      setBusy(false);
    }
  };
  const all = review ? review.changes.length : 0;
  const ids = [...picked];
  return (
    <div className="modal-back">
      <div className="modal draft-review" role="dialog" aria-modal="true" aria-labelledby="draft-review-title" data-testid="draft-review-dialog">
        <div className="confirm-top">
          <h3 id="draft-review-title">Review the agent's draft</h3>
          <button className="iconbtn" onClick={close} title="Close" data-testid="draft-review-close">
            ×
          </button>
        </div>
        {!review ? (
          <p className="muted">Reading the draft…</p>
        ) : (
          <div className="draft-review-body">
            <p className="muted">
              Nothing here is in the dashboard or in saved files yet. Values in the right-hand column are computed in the draft. Accepting is one undo step.
            </p>
            {review.notes.length > 0 && (
              <ul className="draft-notes">
                {review.notes.map((n, i) => (
                  <li key={i}>{n}</li>
                ))}
              </ul>
            )}
            <h4>Changes ({review.changes.length})</h4>
            <ul className="draft-changes" data-testid="draft-changes">
              {review.changes.map((c) => (
                <li key={c.id}>
                  <label>
                    <input
                      type="checkbox"
                      checked={picked.has(c.id)}
                      onChange={(e) => setPicked((cur) => {
                        const n = new Set(cur);
                        if (e.target.checked) n.add(c.id);
                        else n.delete(c.id);
                        return n;
                      })}
                      data-testid={`draft-pick-${c.id}`}
                    />
                    <b>#{c.id}</b> {c.label} <span className="muted">({c.cells} cell{c.cells === 1 ? '' : 's'})</span>
                  </label>
                  {c.steps.length > 1 || c.steps[0] !== c.label ? (
                    <ul className="draft-steps">
                      {c.steps.slice(0, 12).map((st, i) => (
                        <li key={i}>{st}</li>
                      ))}
                      {c.steps.length > 12 && <li className="muted">… {c.steps.length - 12} more steps</li>}
                    </ul>
                  ) : null}
                </li>
              ))}
            </ul>
            {review.removedSheets.length > 0 && <p className="draft-warn">Sheets removed or renamed by the draft: {review.removedSheets.join(', ')}</p>}
            {review.sheets.map((sh) => (
              <section key={sh.sheet} className="draft-sheet" data-testid={`draft-sheet-${sh.sheet}`}>
                <h4>
                  {sh.sheet} {sh.isNew && <span className="build-badge">new sheet</span>} <span className="muted">{sh.total} cell{sh.total === 1 ? '' : 's'}</span>
                </h4>
                {sh.cells.length > 0 && (
                  <table className="draft-diff">
                    <thead>
                      <tr>
                        <th>Cell</th>
                        <th>Accepted now</th>
                        <th>Draft</th>
                      </tr>
                    </thead>
                    <tbody>
                      {sh.cells.map((c) => (
                        <tr key={c.ref} data-testid={`draft-cell-${sh.sheet}!${c.ref}`}>
                          <td className="num">{c.ref}</td>
                          <td>{c.old ? <CellText v={c.old} /> : <span className="muted">(empty)</span>}</td>
                          <td className={c.new?.error ? 'neg' : ''}>{c.new ? <CellText v={c.new} /> : <span className="muted">(cleared)</span>}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </section>
            ))}
            {review.listed < review.total && <p className="muted">Showing the first {review.listed.toLocaleString('en-US')} of {review.total.toLocaleString('en-US')} cells.</p>}
          </div>
        )}
        {error && (
          <p className="open-error" data-testid="draft-review-error">
            {error}
          </p>
        )}
        <div className="modal-actions">
          <button className="btn" disabled={busy || !ids.length} onClick={() => void act(() => window.api.draftDiscard(ids), ids.length === all)} data-testid="draft-discard-selected">
            Discard selected
          </button>
          <span className="spacer" />
          <button className="btn" disabled={busy || !ids.length || ids.length === all} onClick={() => void act(() => window.api.draftAccept(ids), false)} data-testid="draft-accept-selected">
            Accept selected ({ids.length})
          </button>
          <button className="btn primary" disabled={busy || !review} onClick={() => void act(() => window.api.draftAccept())} data-testid="draft-accept-all-review">
            Accept all
          </button>
        </div>
      </div>
    </div>
  );
}

function CellText({ v }: { v: { formatted: string; formula?: string } }) {
  return (
    <>
      <span className="num">{v.formatted === '' ? <span className="muted">(blank)</span> : v.formatted}</span>
      {v.formula && <code className="draft-formula">{v.formula}</code>}
    </>
  );
}

// ---------------------------------------------------------------- save dialog
function SaveModal() {
  const req = useUi((u) => u.save);
  const [prep, setPrep] = useState<SavePrepare | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [done, setDone] = useState<SaveOutcome | null>(null);
  useEffect(() => {
    if (!req) {
      setPrep(null);
      setError(null);
      setDone(null);
      return;
    }
    let alive = true;
    void window.api.savePrepare().then(
      async (p) => {
        if (!alive) return;
        // Quick save: the file NextCell wrote in this session, nothing lost, no draft left out.
        if (!req.as && p.ownPath && !p.losses.length && !p.draftChanges) {
          await commit('same', p);
          return;
        }
        setPrep(p);
      },
      (e) => alive && setError(cleanError(e)),
    );
    return () => {
      alive = false;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [req]);
  if (!req) return null;
  const close = () => setUi({ save: null, busy: false });
  async function commit(choice: 'copy' | 'overwrite' | 'same', p = prep) {
    setBusy(true);
    setUi({ busy: true });
    setError(null);
    try {
      const out = await window.api.saveCommit(choice);
      if (!out) {
        if (!p) close();
        return;
      }
      if (choice === 'same') {
        toast(`Saved ${out.fileName}`);
        close();
        return;
      }
      setDone(out);
    } catch (e) {
      setError(cleanError(e));
      if (!p) setPrep(await window.api.savePrepare().catch(() => null));
    } finally {
      setBusy(false);
      setUi({ busy: false });
    }
  }
  return (
    <div className="modal-back">
      <div className="modal save-dialog" role="dialog" aria-modal="true" aria-labelledby="save-title" data-testid="save-dialog">
        <div className="confirm-top">
          <h3 id="save-title">{done ? 'Saved' : prep?.isNew ? 'Save workbook' : `Save ${prep?.fileName ?? ''}`}</h3>
          <button className="iconbtn" onClick={close} title="Close" data-testid="save-close">
            ×
          </button>
        </div>
        {done ? (
          <div data-testid="save-done">
            <p>
              Saved to <code>{done.path}</code>.
            </p>
            <p className="muted">
              Read back with NextCell's own reader: {done.cellsCompared.toLocaleString('en-US')} cells and {done.formulaCells.toLocaleString('en-US')} formulas are as in NextCell. Opened again in a separate engine:{' '}
              <b data-testid="save-done-parity">
                {done.parity.match.toLocaleString('en-US')} of {done.parity.total.toLocaleString('en-US')}
              </b>{' '}
              formulas recompute to the values saved in the file{done.parity.issues ? ` (${done.parity.issues} to review in Checks)` : ''}.
            </p>
            <p className="muted">How the file looks in Excel has not been checked: NextCell has no copy of Excel to open it with.</p>
          </div>
        ) : !prep ? (
          <p className="muted">{error ? '' : 'Checking what the saved file would keep (a trial save, read back)…'}</p>
        ) : (
          <div className="save-body">
            {prep.draftChanges > 0 && (
              <p className="draft-warn" data-testid="save-draft-warning">
                {prep.draftChanges} agent change set{prep.draftChanges === 1 ? ' is' : 's are'} still in the draft and will not be saved. Accept {prep.draftChanges === 1 ? 'it' : 'them'} first to include {prep.draftChanges === 1 ? 'it' : 'them'}.
              </p>
            )}
            {prep.macroEnabled && (
              <p className="draft-warn" data-testid="save-macro">
                This workbook has macros. NextCell saves only a macro-free .xlsx copy and never overwrites the original.
              </p>
            )}
            {prep.losses.length ? (
              <>
                <p>
                  <b>Saving as .xlsx would not keep everything in this file:</b>
                </p>
                <ul className="save-losses" data-testid="save-losses">
                  {prep.losses.map((l) => (
                    <li key={l.kind} data-kind={l.kind}>
                      {l.what}
                      {l.examples?.length && !l.what.includes(l.examples[0]) ? <span className="muted"> (e.g. {l.examples.slice(0, 3).join('; ')})</span> : null}
                    </li>
                  ))}
                </ul>
                {!prep.isNew && <p className="muted">The original file is not changed unless you choose to overwrite it.</p>}
              </>
            ) : (
              <p data-testid="save-no-losses">
                A trial save read back with NextCell's own reader keeps every value, formula ({prep.formulaCells.toLocaleString('en-US')}), defined name, cell format and sheet layout NextCell knows about.
              </p>
            )}
            <p className="muted">How the file looks in Excel has not been checked: NextCell has no copy of Excel to open it with.</p>
          </div>
        )}
        {error && (
          <p className="open-error" data-testid="save-error">
            {error}
          </p>
        )}
        <div className="modal-actions">
          {done ? (
            <button className="btn primary" onClick={close} data-testid="save-ok">
              Done
            </button>
          ) : (
            <>
              <button className="btn" onClick={close} disabled={busy}>
                Cancel
              </button>
              <span className="spacer" />
              {prep?.canOverwrite && !req.as && (
                <button className="btn" onClick={() => void commit('overwrite')} disabled={busy} data-testid="save-overwrite">
                  Overwrite original
                </button>
              )}
              {prep?.ownPath && !req.as && !prep.isNew && (
                <button className="btn" onClick={() => void commit('same')} disabled={busy} data-testid="save-same">
                  Save to {prep.fileName}
                </button>
              )}
              <button className="btn primary" onClick={() => void commit('copy')} disabled={busy || !prep} data-testid="save-copy">
                {prep?.isNew ? 'Save…' : prep?.macroEnabled ? 'Save a macro-free copy…' : 'Save a copy…'}
              </button>
            </>
          )}
        </div>
      </div>
    </div>
  );
}

export function BuildModals() {
  useFileCommands();
  const t = useUi((u) => u.toast);
  return (
    <>
      <SaveModal />
      <DraftReviewModal />
      {t && (
        <div className="build-toast" role="status" data-testid="build-toast">
          {t}
        </div>
      )}
    </>
  );
}

// ---------------------------------------------------------------- sheet tabs
/** Sheet tabs: accepted sheets, then sheets that exist only in the draft. */
export function useTabSheets(): Array<{ name: string; draftOnly: boolean; hasDraft: boolean; removed: boolean }> {
  const wb = useStore((s) => s.workbook);
  if (!wb) return [];
  const d = wb.draft;
  const base = wb.sheets.map((s) => ({ name: s.name, draftOnly: false, hasDraft: !!d?.cellsBySheet[s.name]?.length, removed: !!d?.removedSheets.includes(s.name) }));
  if (!d) return base;
  const extra = d.draftSheets.filter((s) => !wb.sheets.some((b) => b.name === s.name)).map((s) => ({ name: s.name, draftOnly: true, hasDraft: true, removed: false }));
  return [...base, ...extra];
}

/** What a sheet tab shows: the draft (default when the sheet has draft changes) or the accepted sheet. */
export function useSheetView(sheet: string): { binding: ResolvedBinding | null; error: string | null; view: 'draft' | undefined; toggle: ReactElement | null } {
  const wb = useStore((s) => s.workbook);
  const revision = useStore((s) => s.revision);
  const d = wb?.draft;
  const inBase = !!wb?.sheets.some((s) => s.name === sheet);
  const inDraft = !!d?.draftSheets.some((s) => s.name === sheet);
  const hasDraft = !!d && inDraft && (!inBase || !!d.cellsBySheet[sheet]?.length || d.changes > 0);
  const [pref, setPref] = useState<'draft' | 'accepted'>('draft');
  const view = hasDraft && (pref === 'draft' || !inBase) ? 'draft' : undefined;
  const [data, setData] = useState<{ binding: ResolvedBinding | null; error: string | null }>({ binding: null, error: null });
  useEffect(() => {
    let alive = true;
    void window.api.sheetRange(sheet, view).then((b) => {
      if (!alive) return;
      setData((cur) => (b ? (cur.binding?.sheet === b.sheet && cur.binding.range === b.range ? cur : { binding: b, error: null }) : { binding: null, error: `Sheet "${sheet}" is not in the ${view ? 'draft' : 'workbook'}` }));
    });
    return () => {
      alive = false;
    };
  }, [sheet, view, revision, wb?.id, wb?.formatRevision]);
  const toggle =
    hasDraft && inBase ? (
      <span className="colors-toggle" data-testid="draft-view-toggle">
        <button className={view ? 'on' : ''} onClick={() => setPref('draft')} data-testid="view-draft">
          Draft
        </button>
        <button className={!view ? 'on' : ''} onClick={() => setPref('accepted')} data-testid="view-accepted">
          Accepted
        </button>
      </span>
    ) : hasDraft ? (
      <span className="build-badge" data-testid="draft-only-sheet">
        draft only
      </span>
    ) : null;
  return { ...data, view, toggle };
}

/** Draft cells of a sheet (for highlighting in the sheet view). */
export function useDraftCells(sheet: string, view: 'draft' | undefined): Set<string> | null {
  const list = useStore((s) => (view ? s.workbook?.draft?.cellsBySheet[sheet] : undefined));
  const [set, setSet] = useState<Set<string> | null>(null);
  useEffect(() => setSet(list?.length ? new Set(list) : null), [list]);
  return set;
}
