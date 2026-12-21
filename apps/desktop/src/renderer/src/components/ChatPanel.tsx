/**
 * The agent window: agent / model / effort / skills controls, the safety
 * badge, the conversation (with clickable component and cell references),
 * context chips for highlight-to-agent, and the message box.
 */
import { Fragment, cloneElement, isValidElement, useEffect, useMemo, useRef, useState, type ReactElement, type ReactNode } from 'react';
import type { AgentInfo, SelectionItem } from '@shared/agents';
import { getState, pulseTarget, selectCell, setState, useReadOnly, useStore, type ChatItem } from '../store';
import { addChips, quoteItem, splitRefs } from '../lib/selection';
import { renderMarkdown } from './widgets';
import './agent.css';

const ERROR_TITLES: Record<string, string> = {
  'cli-missing': '{agent} not found',
  'logged-out': 'Sign in to {agent}',
  'rate-limited': 'Usage limit reached',
  budget: 'Spending limit reached',
  crashed: 'The agent stopped',
  mcp: 'Workbook tools unavailable',
  unknown: 'Something went wrong',
};

function toolLabel(name: string, input: unknown): string {
  const i = (input ?? {}) as Record<string, unknown>;
  switch (name) {
    case 'add_component':
      return `${i.type ?? ''} ${i.title ? `“${i.title}”` : ''}`.trim();
    case 'read_range':
      return `${i.sheet}!${i.range}`;
    case 'trace':
      return `${i.cell} ${i.direction}`;
    case 'find_cells':
      return `“${i.query}”`;
    case 'set_cell':
      return `${i.cell} ← ${i.input}`;
    case 'update_component':
    case 'remove_component':
    case 'move_component':
      return String(i.id ?? '');
    default:
      return '';
  }
}
export { toolLabel };

// ---------- references in replies ----------

/** Scroll to a component on the dashboard and pulse it; or reveal a range in its sheet. */
export function revealComponent(id: string): void {
  setState({ view: { kind: 'dashboard' } });
  requestAnimationFrame(() => {
    document.querySelector(`[data-testid="comp-${CSS.escape(id)}"]`)?.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
    pulseTarget(`c:${id}`);
  });
}

export function revealRange(sheet: string, range: string): void {
  const start = range.split(':')[0];
  selectCell({ sheet, ref: start }, { reveal: true });
  setState((s) => ({ picks: { ...s.picks, components: [], chart: null, range: range.includes(':') ? { sheet, range } : null } }));
  pulseTarget(`r:${sheet}!${range}`);
}

function useRefTargets(): { ids: string[]; sheets: string[] } {
  const spec = useStore((s) => s.spec);
  const sheets = useStore((s) => s.workbook?.sheets);
  return useMemo(() => ({ ids: spec?.components.map((c) => c.id) ?? [], sheets: sheets?.map((s) => s.name) ?? [] }), [spec, sheets]);
}

function linkText(text: string, t: { ids: string[]; sheets: string[] }, keyBase: string): ReactNode {
  const parts = splitRefs(text, t.ids, t.sheets);
  if (parts.length === 1 && !('component' in parts[0]) && !('sheet' in parts[0])) return text;
  return parts.map((p, i) =>
    'component' in p ? (
      <a key={`${keyBase}-${i}`} className="ref-link" data-testid="ref-link" data-ref-component={p.component} title="Show on the dashboard" onClick={() => revealComponent(p.component)}>
        {p.text}
      </a>
    ) : 'sheet' in p ? (
      <a key={`${keyBase}-${i}`} className="ref-link" data-testid="ref-link" data-ref-range={`${p.sheet}!${p.range}`} title="Show these cells" onClick={() => revealRange(p.sheet, p.range)}>
        {p.text}
      </a>
    ) : (
      <Fragment key={`${keyBase}-${i}`}>{p.text}</Fragment>
    ),
  );
}

/** Make component ids and cell addresses inside rendered markdown clickable. */
function linkify(node: ReactNode, t: { ids: string[]; sheets: string[] }, key = 'r'): ReactNode {
  if (typeof node === 'string') return linkText(node, t, key);
  if (Array.isArray(node)) return node.map((n, i) => <Fragment key={`${key}.${i}`}>{linkify(n, t, `${key}.${i}`)}</Fragment>);
  if (isValidElement(node)) {
    const el = node as ReactElement<{ children?: ReactNode }>;
    if (el.props.children === undefined) return el;
    return cloneElement(el, undefined, linkify(el.props.children, t, key));
  }
  return node;
}

function ToolRow({ item }: { item: ChatItem }) {
  const t = item.tool!;
  return (
    <div className={`tool ${t.isError ? 'err' : ''}`} data-testid="chat-tool" data-tool={t.name} title={t.summary}>
      {!t.done ? <span className="spinner" /> : t.isError ? <span className="cross">✕</span> : <span className="tick">✓</span>}
      <span className="tname">{t.name}</span>
      <span className="tsum">{toolLabel(t.name, t.input) || t.summary}</span>
    </div>
  );
}

// ---------- controls ----------

const LockIcon = () => (
  <svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round">
    <rect x="3" y="7" width="10" height="7" rx="1.5" />
    <path d="M5.5 7V5a2.5 2.5 0 015 0v2" />
  </svg>
);
const WarnIcon = () => (
  <svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round">
    <path d="M8 2l6.5 11.5h-13z" />
    <path d="M8 6.5v3.2M8 11.8v.1" />
  </svg>
);

export async function loadRunSettings(): Promise<void> {
  try {
    setState({ runSettings: await window.api.agentRunSettings() });
  } catch {
    /* no workbook yet */
  }
}

/** Switch agent for this workbook, after the one-time confirmation for agents that keep their own tools. */
export async function chooseAgent(a: AgentInfo, scope: 'workbook' | 'default' = 'workbook'): Promise<boolean> {
  const cat = getState().catalog;
  if (!a.lockedDown && !cat?.confirmedUnlocked.includes(a.id)) {
    const ok = await confirmUnlocked(a);
    if (!ok) return false;
    await window.api.agentConfirmUnlocked(a.id);
  }
  if (scope === 'default') setState({ catalog: await window.api.agentSetDefault(a.id) });
  else setState({ runSettings: await window.api.agentSetRunSettings({ agentId: a.id }, 'workbook') });
  await loadRunSettings();
  return true;
}

/** The one-time "this agent can also use its own tools" confirmation (UnlockDialog renders it). */
let pendingUnlock: { agent: AgentInfo; resolve: (ok: boolean) => void } | null = null;
const unlockListeners = new Set<() => void>();
function confirmUnlocked(agent: AgentInfo): Promise<boolean> {
  return new Promise((resolve) => {
    pendingUnlock = { agent, resolve };
    unlockListeners.forEach((l) => l());
  });
}

export function UnlockDialog() {
  const [, force] = useState(0);
  useEffect(() => {
    const l = () => force((n) => n + 1);
    unlockListeners.add(l);
    return () => void unlockListeners.delete(l);
  }, []);
  if (!pendingUnlock) return null;
  const { agent, resolve } = pendingUnlock;
  const answer = (ok: boolean) => {
    pendingUnlock = null;
    resolve(ok);
    force((n) => n + 1);
  };
  return (
    <div className="modal-back" style={{ zIndex: 120 }}>
      <div className="modal perm" role="alertdialog" aria-modal="true" data-testid="unlock-dialog">
        <h3 style={{ margin: '0 0 8px' }}>Use {agent.name} with this workbook?</h3>
        <p style={{ fontSize: 12.5, lineHeight: 1.5, margin: '0 0 8px' }}>
          Claude Code runs here with <b>only the workbook tools</b>. {agent.name} is different: it can also use <b>its own tools on your Mac</b> (for example running commands, reading files or browsing), and NextCell cannot remove them.
        </p>
        <ul style={{ fontSize: 12, lineHeight: 1.5, margin: '0 0 8px', paddingLeft: 18 }}>
          <li>NextCell gives it no file or terminal access of its own, runs it in an empty folder with a minimal environment, and asks you before every action it requests (deny is the default).</li>
          <li>Workbook content you send goes to: <b>{agent.dataGoesTo}</b>.</li>
          <li>Sign-in stays in {agent.name}; NextCell never sees its credentials.</li>
        </ul>
        <div className="modal-actions">
          <button className="btn" onClick={() => answer(false)} data-testid="unlock-cancel" autoFocus>
            Keep Claude Code
          </button>
          <button className="btn primary" onClick={() => answer(true)} data-testid="unlock-ok">
            Use {agent.name}
          </button>
        </div>
      </div>
    </div>
  );
}

function SkillsPopover({ onClose }: { onClose: () => void }) {
  const rs = useStore((s) => s.runSettings);
  const ref = useRef<HTMLDivElement>(null);
  useEffect(() => {
    const down = (e: MouseEvent) => {
      if (ref.current && !ref.current.contains(e.target as Node) && !(e.target as HTMLElement).closest('[data-testid="skills-button"]')) onClose();
    };
    window.addEventListener('mousedown', down);
    return () => window.removeEventListener('mousedown', down);
  }, [onClose]);
  if (!rs) return null;
  const on = new Set(rs.effective.skills ?? []);
  const allowedUser = new Set(rs.enabledUserSkills);
  const toggle = async (id: string, value: boolean) => {
    const next = value ? [...on, id] : [...on].filter((x) => x !== id);
    setState({ runSettings: await window.api.agentSetRunSettings({ skills: next }, 'workbook') });
  };
  const bundled = rs.skills.filter((s) => s.source === 'bundled');
  const user = rs.skills.filter((s) => s.source === 'user');
  return (
    <div className="skills-pop" ref={ref} data-testid="skills-popover">
      <h5>NextCell skills</h5>
      {bundled.map((s) => (
        <label key={s.id} className="skill-row" data-testid="skill-row" data-skill={s.id}>
          <input type="checkbox" checked={on.has(s.id)} onChange={(e) => void toggle(s.id, e.target.checked)} />
          <span className="nm">{s.name}</span>
          <span className="ds">{s.description}</span>
        </label>
      ))}
      <p className="skills-note">
        {rs.skillDelivery === 'appended-instructions'
          ? 'Sent as instructions with every message. Claude Code stays locked to the workbook tools.'
          : 'Sent as instructions at the start of the next message (this agent has no skill mechanism NextCell can use).'}
      </p>
      <h5>Your skills</h5>
      {user.length === 0 && <p className="skills-note">None found in ~/.claude/skills, ~/.agents/skills or installed Claude Code plugins.</p>}
      {user.length > 0 && (
        <div className="skills-warn">
          Off by default. A personal skill sees the workbook content you send. Skills that need a shell, files or the web will not work here: those tools stay disabled. Allow one in <b>Agents settings</b> first.
        </div>
      )}
      {user.map((s) => {
        const allowed = allowedUser.has(s.id);
        return (
          <label key={s.id} className={`skill-row ${allowed ? '' : 'disabled'}`} data-testid="skill-row" data-skill={s.id} title={s.path}>
            <input type="checkbox" disabled={!allowed} checked={allowed && on.has(s.id)} onChange={(e) => void toggle(s.id, e.target.checked)} />
            <span className="nm">
              {s.name}
              {s.needsTools && <span className="tag warn">needs tools</span>}
              {!allowed && <span className="tag">not allowed</span>}
            </span>
            <span className="ds">{s.description || '(no description)'}</span>
          </label>
        );
      })}
    </div>
  );
}

function AgentBar() {
  const rs = useStore((s) => s.runSettings);
  const catalog = useStore((s) => s.catalog);
  const status = useStore((s) => s.agent);
  const running = status.state === 'running' || status.state === 'starting';
  const [skillsOpen, setSkillsOpen] = useState(false);
  const agent = rs?.agent ?? catalog?.agents.find((a) => a.id === status.agentId) ?? null;
  const usable = (catalog?.agents ?? []).filter((a) => a.status !== 'not-installed');
  const set = async (patch: { model?: string; effort?: string }) => setState({ runSettings: await window.api.agentSetRunSettings(patch, 'workbook') });
  const model = rs?.effective.model ?? rs?.models?.currentValue ?? (agent?.backend === 'claude-cli' ? 'default' : '');
  const effort = rs?.effective.effort ?? rs?.efforts?.currentValue ?? '';
  const skillCount = rs?.effective.skills?.length ?? 0;
  const locked = agent ? agent.lockedDown : (status.lockedDown ?? true);
  const name = agent?.name ?? status.agentName ?? 'Claude Code';
  return (
    <div className="agent-bar" data-testid="agent-bar">
      <div className="agent-row">
        <select
          className="agent-select agent"
          data-testid="agent-picker"
          value={agent?.id ?? status.agentId ?? 'claude-code'}
          title="Agent for this workbook"
          onChange={(e) => {
            const a = catalog?.agents.find((x) => x.id === e.target.value);
            if (a) void chooseAgent(a);
          }}
        >
          {!usable.some((a) => a.id === (agent?.id ?? status.agentId)) && <option value={agent?.id ?? status.agentId ?? 'claude-code'}>{name}</option>}
          {usable.map((a) => (
            <option key={a.id} value={a.id} disabled={a.status === 'acp-unsupported'}>
              {a.name}
              {a.status === 'not-logged-in' ? ' (sign in)' : a.status === 'acp-unsupported' ? ' (no ACP)' : ''}
            </option>
          ))}
        </select>
        {rs?.models && rs.models.options.length > 0 && (
          <select className="agent-select model" data-testid="model-picker" value={model} title={`Model${running ? ' · applies from your next message' : ''}`} onChange={(e) => void set({ model: e.target.value })}>
            {!rs.models.options.some((o) => o.value === model) && model && <option value={model}>{model}</option>}
            {rs.models.options.map((o) => (
              <option key={o.value} value={o.value} title={o.description}>
                {o.name}
              </option>
            ))}
          </select>
        )}
        {rs?.efforts && rs.efforts.options.length > 0 && (
          <select className="agent-select effort" data-testid="effort-picker" value={effort} title={`Effort${running ? ' · applies from your next message' : ''}`} onChange={(e) => void set({ effort: e.target.value })}>
            <option value="">{agent?.backend === 'claude-cli' ? 'Effort: auto' : 'Thinking: default'}</option>
            {rs.efforts.options.map((o) => (
              <option key={o.value} value={o.value}>
                {o.name}
              </option>
            ))}
          </select>
        )}
        <button className={`agent-iconbtn ${skillCount ? 'on' : ''}`} data-testid="skills-button" title="Skills for this conversation" onClick={() => setSkillsOpen((o) => !o)}>
          <svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinejoin="round">
            <path d="M8 1.5l1.9 4 4.4.5-3.3 3 .9 4.4L8 11.2l-3.9 2.2.9-4.4-3.3-3 4.4-.5z" />
          </svg>
          {skillCount > 0 && <span className="n">{skillCount}</span>}
        </button>
        <button className="agent-iconbtn" data-testid="agents-settings" title="Agents settings" onClick={() => setState({ agentsOpen: true })}>
          <svg width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.5">
            <circle cx="8" cy="8" r="2.2" />
            <path d="M8 1.5v2M8 12.5v2M1.5 8h2M12.5 8h2M3.4 3.4l1.4 1.4M11.2 11.2l1.4 1.4M3.4 12.6l1.4-1.4M11.2 4.8l1.4-1.4" strokeLinecap="round" />
          </svg>
        </button>
      </div>
      <div className={`safety ${locked ? 'locked' : 'open'}`} data-testid="safety-badge" data-locked={locked ? '1' : '0'} title={`Workbook content you send goes to: ${agent?.dataGoesTo ?? status.dataGoesTo ?? 'Anthropic'}`}>
        {locked ? <LockIcon /> : <WarnIcon />}
        <span>{locked ? 'Workbook tools only' : 'This agent can also use its own tools on your Mac'}</span>
        <span className="to" data-testid="data-goes-to">→ {shortVendor(agent?.dataGoesTo ?? status.dataGoesTo ?? 'Anthropic')}</span>
      </div>
      {skillsOpen && <SkillsPopover onClose={() => setSkillsOpen(false)} />}
    </div>
  );
}

function shortVendor(s: string): string {
  if (/^unknown/i.test(s)) return 'destination unknown';
  return s.replace(/\s*\(.*\)$/, '').replace(/^The model provider configured in /, 'provider set in ');
}

// ---------- chips ----------

const CHIP_KIND: Record<SelectionItem['kind'], string> = { component: '▦', range: '⊞', 'chart-point': '◉', quote: '❝' };

function Chips() {
  const chips = useStore((s) => s.chips);
  if (!chips.length) return null;
  return (
    <div className="chips" data-testid="context-chips">
      {chips.map((c, i) => (
        <span key={i} className="ctx-chip" data-testid="context-chip" data-kind={c.kind}>
          <span className="k">{CHIP_KIND[c.kind]}</span>
          <span
            className="l"
            title={c.label}
            onClick={() => (c.kind === 'component' ? revealComponent(c.id) : c.kind === 'range' ? revealRange(c.sheet, c.range) : c.kind === 'chart-point' ? revealComponent(c.componentId) : undefined)}
          >
            {c.label}
          </span>
          <button aria-label={`Remove ${c.label}`} title="Remove" data-testid="context-chip-remove" onClick={() => setState((s) => ({ chips: s.chips.filter((_, j) => j !== i) }))}>
            ×
          </button>
        </span>
      ))}
    </div>
  );
}

// ---------- the chat ----------

export function Chat() {
  const chat = useStore((s) => s.chat);
  const agent = useStore((s) => s.agent);
  const hasWorkbook = useStore((s) => Boolean(s.workbook));
  const workbookId = useStore((s) => s.workbook?.id);
  const hasComponents = useStore((s) => (s.spec?.components.length ?? 0) > 0);
  const focusComposer = useStore((s) => s.focusComposer);
  const hint = useStore((s) => s.composerHint);
  const chips = useStore((s) => s.chips);
  const targets = useRefTargets();
  // The agent works on the calculated workbook: not while it loads, nor when it is too large.
  const ro = useReadOnly();
  const [text, setText] = useState('');
  const [quote, setQuote] = useState<{ x: number; y: number; text: string } | null>(null);
  const body = useRef<HTMLDivElement>(null);
  const box = useRef<HTMLTextAreaElement>(null);
  const running = agent.state === 'running' || agent.state === 'starting';
  const agentName = agent.agentName ?? 'Claude';
  useEffect(() => {
    body.current?.scrollTo({ top: body.current.scrollHeight });
  }, [chat]);
  useEffect(() => {
    void loadRunSettings();
  }, [workbookId, agent.agentId]);
  useEffect(() => {
    if (focusComposer) box.current?.focus();
  }, [focusComposer]);
  const send = () => {
    const t = text.trim();
    if (!t || ro) return;
    setText('');
    const ctx = getState().chips;
    setState({ chips: [], composerHint: null });
    void window.api.agentSend(t, ctx.length ? ctx : undefined);
  };
  const visible = chat.filter((c) => c.role !== 'status' || (c.text.includes(' ') && c.text.length < 200));
  const onMouseUp = () => {
    const sel = window.getSelection();
    const t = sel?.toString().trim() ?? '';
    if (!sel || !t || !sel.rangeCount) return setQuote(null);
    const host = (sel.anchorNode instanceof Element ? sel.anchorNode : sel.anchorNode?.parentElement)?.closest('.msg.assistant, .report');
    if (!host) return setQuote(null);
    const r = sel.getRangeAt(0).getBoundingClientRect();
    setQuote({ x: r.left + r.width / 2, y: r.top - 6, text: t });
  };
  return (
    <>
      <AgentBar />
      <div className="side-body" ref={body} data-testid="chat" onMouseUp={onMouseUp} onScroll={() => quote && setQuote(null)}>
        {!visible.length && (
          <div className="empty-side">
            {hasWorkbook ? (
              agent.lockedDown === false ? (
                <>
                  {agentName} builds the dashboard with the app's workbook tools.
                  <br />
                  It may also have its own tools; NextCell asks you before each one.
                </>
              ) : (
                <>
                  Claude builds the dashboard with the app's own tools.
                  <br />
                  It cannot run commands, read files or browse the web.
                </>
              )
            ) : (
              'Open a workbook to start.'
            )}
            {hasWorkbook && (
              <div style={{ marginTop: 10, fontSize: 11 }}>
                Select dashboard tiles or cells, then <span className="kbd">⌘L</span> to ask about them.
              </div>
            )}
          </div>
        )}
        {visible.map((c) => {
          if (c.role === 'tool') return c.tool!.name === 'report' ? null : <ToolRow key={c.id} item={c} />;
          if (c.role === 'report')
            return (
              <div key={c.id} className="report" data-testid="chat-report">
                <h4>
                  <span className="agent-mark">✦</span> Report from {agentName}
                </h4>
                <div className="md">{linkify(renderMarkdown(c.text), targets)}</div>
              </div>
            );
          if (c.role === 'error')
            return (
              <div key={c.id} className={`banner ${c.code === 'rate-limited' || c.code === 'budget' ? 'warn' : ''}`} data-testid="agent-error" data-code={c.code}>
                <h4>{(ERROR_TITLES[c.code ?? 'unknown'] ?? 'Error').replace('{agent}', agent.agentName ?? 'Claude Code')}</h4>
                <p>{c.text}</p>
                <div>
                  <button className="btn" onClick={() => void window.api.agentStart(hasComponents ? 'Continue where you left off.' : undefined)} disabled={running || !!ro} title={ro?.short}>
                    Retry
                  </button>
                </div>
              </div>
            );
          return (
            <div key={c.id} className={`msg ${c.role} ${c.role === 'assistant' ? 'md' : ''}`} data-testid={`chat-${c.role}`}>
              {c.role === 'assistant' ? linkify(renderMarkdown(c.text), targets) : c.text}
            </div>
          );
        })}
      </div>
      {quote && (
        <button
          className="btn quote-pop"
          style={{ left: quote.x, top: quote.y }}
          data-testid="quote-button"
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => {
            setState((s) => ({ chips: addChips(s.chips, [quoteItem(quote.text)]), focusComposer: s.focusComposer + 1 }));
            setQuote(null);
            window.getSelection()?.removeAllRanges();
          }}
        >
          Quote in chat <span className="kbd">⌘L</span>
        </button>
      )}
      <div className="composer">
        <Chips />
        {ro && (
          <div className="composer-readonly" data-testid="composer-readonly" title={ro.reason}>
            {ro.kind === 'loading' ? 'The assistant is available once the workbook has loaded.' : 'The assistant is unavailable: this workbook is too large to recalculate in NextCell.'}
          </div>
        )}
        <textarea
          ref={box}
          placeholder={hasWorkbook ? (ro ? ro.short : (hint ?? (chips.length ? `Ask about or change the selection…` : `Ask ${agent.agentName ?? 'Claude'} to change the dashboard…`))) : 'Open a workbook first'}
          value={text}
          disabled={!hasWorkbook || !!ro}
          data-testid="composer"
          onChange={(e) => setText(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter' && !e.shiftKey) {
              e.preventDefault();
              send();
            }
          }}
        />
        <div className="composer-row">
          <span className="grow" data-testid="composer-status">
            {agent.canResume ? 'Continues the saved session' : 'New session'} · ${agent.totalCostUsd.toFixed(2)} spent
          </span>
          {running ? (
            <button className="btn" onClick={() => void window.api.agentStop()} data-testid="agent-stop">
              Stop
            </button>
          ) : (
            !hasComponents &&
            hasWorkbook && (
              <button className="btn" onClick={() => void window.api.agentStart()} disabled={!!ro} title={ro?.short} data-testid="agent-build">
                Build dashboard
              </button>
            )
          )}
          <button className="btn primary" onClick={send} disabled={!text.trim() || !hasWorkbook || !!ro} title={ro?.short} data-testid="composer-send">
            Send
          </button>
        </div>
      </div>
    </>
  );
}
