import { useEffect, useRef, useState } from 'react';
import type { CellAddress, CellData, CellValue, FormattingIssue, ParityReport, ParityStatus, VbaModule } from '@shared/ipc';
import { selectCell, setState, useReadOnly, useStore } from '../store';
import { Chat, toolLabel } from './ChatPanel';

function Activity() {
  const chat = useStore((s) => s.chat);
  const items = chat.filter((c) => c.role !== 'assistant' && c.role !== 'user');
  const t0 = items[0]?.at ?? 0;
  return (
    <div className="side-body" data-testid="activity">
      {!items.length && <div className="empty-side">Tool calls, status and cost appear here.</div>}
      <div className="timeline">
        {items.map((c) => {
          const dt = ((c.at - t0) / 1000).toFixed(1);
          if (c.role === 'tool') {
            const t = c.tool!;
            const dur = t.endedAt ? `${t.endedAt - t.startedAt}ms` : 'running';
            return (
              <div className="tl-row" key={c.id} data-testid="activity-tool" data-tool={t.name}>
                <span className="tl-time">+{dt}s</span>
                <span className={`tl-dot ${t.isError ? 'err' : 'tool'}`} />
                <span className="tl-text">
                  <code>{t.name}</code> {toolLabel(t.name, t.input)} <span style={{ color: 'var(--muted)' }}>· {dur}</span>
                  {t.summary && <div style={{ color: 'var(--muted)' }}>{t.summary}</div>}
                </span>
              </div>
            );
          }
          return (
            <div className="tl-row" key={c.id} data-testid={`activity-${c.role}`}>
              <span className="tl-time">+{dt}s</span>
              <span className={`tl-dot ${c.role === 'error' ? 'err' : c.role === 'result' ? 'ok' : ''}`} />
              <span className="tl-text">{c.role === 'report' ? 'Report delivered' : c.text}</span>
            </div>
          );
        })}
      </div>
    </div>
  );
}

function TraceList({ title, items, testId }: { title: string; items: { a: CellAddress; c: CellData }[]; testId: string }) {
  return (
    <>
      <div className="trace-h">
        {title} ({items.length})
      </div>
      {items.length ? (
        <div className="trace-list" data-testid={testId}>
          {items.map(({ a, c }) => (
            <button
              key={`${a.sheet}!${a.ref}`}
              className="trace-item"
              data-testid="trace-item"
              data-addr={`${a.sheet}!${a.ref}`}
              onClick={() => selectCell(a, { reveal: true, formula: c.formula ?? null })}
            >
              <span className="a">
                {a.sheet}!{a.ref}
              </span>
              <span className="v num">{c.formatted || '(empty)'}</span>
              {c.formula && <span className="f">{c.formula}</span>}
            </button>
          ))}
        </div>
      ) : (
        <div style={{ color: 'var(--muted)', fontSize: 12 }}>None</div>
      )}
    </>
  );
}

function Trace() {
  const selection = useStore((s) => s.selection);
  const revision = useStore((s) => s.revision);
  const ro = useReadOnly();
  const [data, setData] = useState<{ cell: CellData; pre: { a: CellAddress; c: CellData }[]; dep: { a: CellAddress; c: CellData }[] } | null>(null);
  useEffect(() => {
    let alive = true;
    if (!selection) {
      setData(null);
      return;
    }
    (async () => {
      const cell = await window.api.getCell(selection.sheet, selection.ref);
      const load = async (dir: 'precedents' | 'dependents') => {
        const list = (await window.api.trace(selection.sheet, selection.ref, dir)).slice(0, 200);
        return Promise.all(list.map(async (a) => ({ a, c: await window.api.getCell(a.sheet, a.ref) })));
      };
      const [pre, dep] = await Promise.all([load('precedents'), load('dependents')]);
      if (alive) setData({ cell, pre, dep });
    })().catch(() => alive && setData(null));
    return () => {
      alive = false;
    };
  }, [selection?.sheet, selection?.ref, revision]);
  if (!selection) return <div className="side-body"><div className="empty-side">Select a cell or click a KPI to trace where its number comes from.</div></div>;
  if (ro)
    return (
      <div className="side-body" data-testid="trace">
        <div className="trace-cell">
          {selection.sheet}!{selection.ref}
        </div>
        <div className="empty-side" data-testid="trace-readonly">
          {ro.kind === 'loading' ? 'Precedents and dependents are available once the workbook has loaded.' : 'Precedents and dependents are unavailable: this workbook is too large to recalculate in NextCell.'}
        </div>
      </div>
    );
  return (
    <div className="side-body" data-testid="trace">
      <div className="trace-cell">
        {selection.sheet}!{selection.ref}
      </div>
      {data && (
        <>
          <div className="num" style={{ fontSize: 22, fontWeight: 650 }}>{data.cell.formatted || '(empty)'}</div>
          {data.cell.formula && <div className="trace-formula">{data.cell.formula}</div>}
          <TraceList title="Precedents" items={data.pre} testId="trace-precedents" />
          <TraceList title="Dependents" items={data.dep} testId="trace-dependents" />
        </>
      )}
    </div>
  );
}

type CountKey = ParityStatus | 'near-match';
const STATUS: { key: CountKey; label: string; color: string; help: string }[] = [
  { key: 'match', label: 'Match', color: 'var(--pos)', help: 'Recomputed value equals the value saved in the file' },
  { key: 'mismatch', label: 'Mismatch', color: 'var(--neg)', help: 'Recomputed value differs from the value saved in the file' },
  { key: 'near-match', label: 'Near-match', color: 'var(--s4)', help: 'Differs from the saved value only beyond 1e-12 relative (within 1e-9): neither a match nor a hard mismatch' },
  { key: 'unsupported-fn', label: 'Unsupported function', color: 'var(--warn)', help: 'Uses a function the engine does not implement' },
  { key: 'volatile', label: 'Volatile', color: 'var(--s1)', help: 'NOW, TODAY, RAND…: changes on every recalculation' },
  { key: 'external-link', label: 'External link', color: 'var(--s7)', help: 'Reads another workbook; the saved value is used' },
  { key: 'no-cache', label: 'No saved value', color: 'var(--muted)', help: 'The file has no saved value to compare with' },
];

function fmtValue(v: CellValue): string {
  if (v === null || v === undefined || v === '') return '(empty)';
  if (typeof v === 'number') return Number.isInteger(v) ? v.toLocaleString('en-US') : Number(v.toPrecision(8)).toString();
  return String(v);
}

const CLASS_HELP: Record<string, string> = {
  udf: 'Worksheet function used in cells; needs a JavaScript port to recalculate',
  action: 'Macro run by the user; not run by NextCell',
  external: 'Touches files, other apps, the network or DLLs; never run',
};

function Checks() {
  const workbookId = useStore((s) => s.workbook?.id);
  const contentHash = useStore((s) => s.workbook?.contentHash);
  const ro = useStore((s) => s.workbook?.readOnly?.kind);
  const edited = useStore((s) => s.workbook?.editedCells ?? 0);
  const [parity, setParity] = useState<ParityReport | null>(null);
  const [vba, setVba] = useState<VbaModule[] | null>(null);
  const [fmtIssues, setFmtIssues] = useState<FormattingIssue[] | null>(null);
  useEffect(() => {
    let alive = true;
    void window.api.formattingIssues().then((f) => alive && setFmtIssues(f), () => alive && setFmtIssues(null));
    return () => {
      alive = false;
    };
  }, [workbookId]);
  // The report describes the file as opened; it is computed once per file and not re-run after edits.
  useEffect(() => {
    let alive = true;
    if (ro) setParity(null);
    else void window.api.parityReport().then((p) => alive && setParity(p), () => alive && setParity(null));
    return () => {
      alive = false;
    };
  }, [workbookId, contentHash, ro]);
  useEffect(() => {
    let alive = true;
    if (ro) setVba(null);
    else void window.api.vbaInventory().then((v) => alive && setVba(v), () => alive && setVba(null));
    return () => {
      alive = false;
    };
  }, [workbookId, ro]);
  const total = parity?.totalFormulaCells ?? 0;
  const pct = parity && total ? (parity.counts.match / total) * 100 : 100;
  const near = parity ? (parity.nearMatchCount ?? parity.issues.filter((i) => i.nearMatch).length) : 0;
  // Near-matches are reported inside counts.mismatch; shown here as their own count.
  const count = (k: CountKey): number => (!parity ? 0 : k === 'near-match' ? near : k === 'mismatch' ? parity.counts.mismatch - near : parity.counts[k]);
  const caveats = parity?.provenance?.caveats ?? [];
  const sheetsOut = parity?.unsupportedSheets ?? [];
  const procs = vba?.reduce((n, m) => n + m.procedures.length, 0) ?? 0;
  const SHOWN = 150;
  return (
    <div className="side-body checks" data-testid="checks">
      {ro && (
        <section data-testid="checks-parity-pending">
          <span className="trace-h" style={{ margin: 0 }}>Formula parity</span>
          <p className="checks-sub">
            {ro === 'loading'
              ? "Verifying… Every formula is recalculated and checked against the values saved in the file once the workbook has loaded."
              : 'Not checked: this workbook is too large to recalculate in NextCell. The values shown are the ones Excel saved.'}
          </p>
        </section>
      )}
      {parity?.basis === 'new' && (
        <section data-testid="checks-parity-new">
          <span className="trace-h" style={{ margin: 0 }}>Formula parity</span>
          <p className="checks-sub">New workbook: nothing to check against. After it is saved, NextCell checks every formula against the values in the saved file.</p>
        </section>
      )}
      {parity && parity.basis !== 'new' && (
        <section data-testid="checks-parity">
          {caveats.length > 0 && (
            <div className="checks-caveats" data-testid="checks-caveats">
              {caveats.map((c) => (
                <p key={c}>{c}</p>
              ))}
            </div>
          )}
          <div className="checks-head">
            <span className="trace-h" style={{ margin: 0 }}>Formula parity vs values saved in the file</span>
            <span className={`status-pill ${parity.issues.length ? 'warn' : 'good'}`}>{parity.issues.length ? `${parity.issues.length} to review` : edited ? 'All matched as opened' : 'All match'}</span>
          </div>
          <div className="checks-score">
            <span className="num" data-testid="checks-parity-pct">{pct.toFixed(1)}%</span>
            <span>
              <b data-testid="checks-parity-match">{parity.counts.match.toLocaleString('en-US')}</b> of <b data-testid="checks-parity-total">{total.toLocaleString('en-US')}</b> formulas recompute to the value saved in the file, as opened
              {(parity.arrayCells ?? 0) > 0 && (
                <span className="checks-sub" data-testid="checks-array-cells" data-count={parity.arrayCells}>
                  {' '}
                  (includes {parity.arrayCells!.toLocaleString('en-US')} array-formula cells, each compared)
                </span>
              )}
            </span>
          </div>
          {edited > 0 && (
            <div className="checks-edited" data-testid="checks-edited">
              Checked as opened; {edited} {edited === 1 ? 'cell' : 'cells'} edited since. Edits are not re-checked against the file.
            </div>
          )}
          <div className="parity-bar" title="Formula cells by status">
            {STATUS.filter((st) => count(st.key) > 0).map((st) => (
              <div key={st.key} style={{ width: `${(count(st.key) / (total || 1)) * 100}%`, background: st.color }} title={`${st.label}: ${count(st.key)}`} />
            ))}
          </div>
          <div className="checks-counts">
            {STATUS.map((st) => (
              <div key={st.key} className={`checks-count ${count(st.key) ? '' : 'zero'}`} title={st.help} data-testid={`checks-count-${st.key}`} data-count={count(st.key)}>
                <span className="sw" style={{ background: st.color }} />
                <span className="l">{st.label}</span>
                <span className="n num">{count(st.key).toLocaleString('en-US')}</span>
              </div>
            ))}
          </div>
          {parity.unsupportedFunctions.length > 0 && (
            <div className="checks-fns" data-testid="checks-unsupported">
              <span className="l">Unsupported functions</span>
              {parity.unsupportedFunctions.map((f) => (
                <code key={f} className="fn-chip">{f}</code>
              ))}
            </div>
          )}
          {parity.issues.length > 0 && (
            <>
              <div className="trace-h">
                Cells to review ({parity.issues.length}){parity.rootCauses?.length ? ` · ${parity.rootCauses.length} root cause${parity.rootCauses.length === 1 ? '' : 's'}` : ''}
              </div>
              <div className="trace-list" data-testid="checks-issues">
                {parity.issues.slice(0, SHOWN).map((i) => {
                  const st = STATUS.find((x) => x.key === (i.nearMatch ? 'near-match' : i.status))!;
                  return (
                    <button
                      key={`${i.sheet}!${i.ref}`}
                      className="trace-item issue"
                      data-testid="checks-issue"
                      data-addr={`${i.sheet}!${i.ref}`}
                      onClick={() => !i.sheetNotLoaded && selectCell({ sheet: i.sheet, ref: i.ref }, { reveal: true, formula: i.formula })}
                      title={i.sheetNotLoaded ? `${i.formula} (on a sheet NextCell does not load)` : i.formula}
                    >
                      <span className="a">{i.sheet}!{i.ref}</span>
                      <span className="v">
                        <span className="sw" style={{ background: st.color }} /> {st.label}
                      </span>
                      <span className="f">
                        {i.status === 'mismatch' ? `saved in file ${fmtValue(i.cached)} · here ${fmtValue(i.computed)}` : i.detail ?? i.formula}
                        {i.rootCause ? ` · caused by ${i.rootCause.sheet}!${i.rootCause.ref}` : ''}
                        {i.status === 'mismatch' && i.detail ? ` · ${i.detail}` : ''}
                      </span>
                    </button>
                  );
                })}
              </div>
              {parity.issues.length > SHOWN && <div className="checks-more">+{parity.issues.length - SHOWN} more (ask Claude for the full parity report)</div>}
            </>
          )}
        </section>
      )}
      {sheetsOut.length > 0 && (
        <section data-testid="checks-unsupported-sheets">
          <div className="checks-head" style={{ marginTop: 6 }}>
            <span className="trace-h" style={{ margin: 0 }}>Sheets not evaluated</span>
            <span className="checks-sub">
              {sheetsOut.length} sheet{sheetsOut.length === 1 ? '' : 's'} · not loaded, values not recomputed
            </span>
          </div>
          {sheetsOut.map((u) => (
            <div key={u.name} className="vba-proc" data-testid="unsupported-sheet" data-sheet={u.name} data-kind={u.kind}>
              <span className="cls cls-external" title={u.kind === 'macrosheet' ? 'Excel 4 macro sheet: its macro formulas are never run' : u.kind === 'dialogsheet' ? 'Excel 5 dialog sheet' : 'Chart sheet: charts are not drawn'}>
                {u.kind === 'macrosheet' ? 'macro' : u.kind === 'dialogsheet' ? 'dialog' : 'chart'}
              </span>
              <span className="pn">
                <code>{u.name}</code>
                <span className="checks-sub">
                  {' '}
                  · {u.formulaCount.toLocaleString('en-US')} formula{u.formulaCount === 1 ? '' : 's'} · {u.cellCount.toLocaleString('en-US')} cell{u.cellCount === 1 ? '' : 's'}
                  {u.state !== 'visible' ? ` · ${u.state === 'veryHidden' ? 'very hidden' : 'hidden'}` : ''}
                </span>
              </span>
            </div>
          ))}
        </section>
      )}
      {fmtIssues && fmtIssues.length > 0 && (
        <section data-testid="checks-formatting">
          <div className="checks-head" style={{ marginTop: 6 }}>
            <span className="trace-h" style={{ margin: 0 }}>Formatting not reproduced</span>
            <span className="checks-sub">
              {fmtIssues.length} item{fmtIssues.length === 1 ? '' : 's'} · shown plain or approximated
            </span>
          </div>
          {fmtIssues.slice(0, 60).map((f, k) => (
            <div key={k} className="fmt-issue" data-testid="formatting-issue">
              <span className="a">
                {f.sheet ? `${f.sheet}${f.range ? `!${f.range}` : ''}` : 'Workbook'} · {f.what}
              </span>
              <span className="why">{f.reason}</span>
            </div>
          ))}
          {fmtIssues.length > 60 && <div className="checks-more">+{fmtIssues.length - 60} more</div>}
        </section>
      )}
      <section data-testid="checks-vba">
        <div className="checks-head" style={{ marginTop: 6 }}>
          <span className="trace-h" style={{ margin: 0 }}>VBA macros</span>
          {ro && <span className="checks-sub">{ro === 'loading' ? 'listed once the workbook has loaded' : 'not listed for a workbook this large'}</span>}
          {vba && vba.length > 0 && (
            <span className="checks-sub">
              {vba.length} module{vba.length === 1 ? '' : 's'} · {procs} procedure{procs === 1 ? '' : 's'} · never executed
            </span>
          )}
        </div>
        {vba && vba.length === 0 && <div className="checks-none">No VBA in this workbook.</div>}
        {vba?.some((m) => !m.procedures.length) && (
          <div className="checks-none" data-testid="vba-empty-modules">
            No procedures in: {vba.filter((m) => !m.procedures.length).map((m) => m.name).join(', ')}
          </div>
        )}
        {vba?.filter((m) => m.procedures.length).map((m) => (
          <div key={m.name} className="vba-mod" data-testid="vba-module" data-module={m.name}>
            <div className="vba-mod-h">
              <code>{m.name}</code>
              <span className="checks-sub">
                {m.kind} · {m.source.split('\n').length} lines
              </span>
            </div>
            {m.procedures.map((p) => (
              <div key={p.name} className="vba-proc" data-testid="vba-proc" data-proc={p.name} data-class={p.classification}>
                <span className={`cls cls-${p.classification}`} title={CLASS_HELP[p.classification]}>
                  {p.classification}
                </span>
                <span className="pn">
                  <span className="k">{p.kind === 'function' ? 'Function' : 'Sub'}</span> <code>{p.name}</code>
                  {p.usedIn.length > 0 && <span className="checks-sub"> · used in {p.usedIn.length} cell{p.usedIn.length === 1 ? '' : 's'}</span>}
                </span>
                {p.reasons.length > 0 && <span className="why">{p.reasons.join('; ')}</span>}
              </div>
            ))}
          </div>
        ))}
      </section>
    </div>
  );
}

export function SidePanel() {
  const tab = useStore((s) => s.rightTab);
  const agent = useStore((s) => s.agent);
  const tools = useStore((s) => s.chat.filter((c) => c.role === 'tool').length);
  const issues = useStore((s) => s.workbook?.parity.issues ?? 0);
  return (
    <aside className="side">
      <div className="side-tabs">
        <div className="tabs">
          {(['agent', 'activity', 'trace', 'checks'] as const).map((t) => (
            <button key={t} className={`tab ${tab === t ? 'active' : ''}`} onClick={() => setState({ rightTab: t })} data-testid={`side-tab-${t}`}>
              {t === 'agent' ? (agent.agentName ?? 'Claude').replace(/ Code$/, '') : t === 'activity' ? `Activity${tools ? ` · ${tools}` : ''}` : t === 'trace' ? 'Trace' : `Checks${issues ? ` · ${issues}` : ''}`}
            </button>
          ))}
        </div>
        <span style={{ flex: 1 }} />
        <span className="chip" data-testid="agent-state">
          <span className={`dot ${agent.state === 'running' || agent.state === 'starting' ? 'running' : agent.state === 'error' ? 'error' : 'ok'}`} />
          {agent.state === 'starting' ? 'starting' : agent.state}
        </span>
      </div>
      {tab === 'agent' ? <Chat /> : tab === 'activity' ? <Activity /> : tab === 'trace' ? <Trace /> : <Checks />}
    </aside>
  );
}
