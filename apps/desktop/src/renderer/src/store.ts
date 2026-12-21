/** Tiny global store (useSyncExternalStore) for renderer state. */
import { useSyncExternalStore } from 'react';
import type { AgentEvent, AgentStatus, CellAddress, ConfirmRequest, HistoryState, LoadStatus, WorkbookSummary } from '@shared/ipc';
import type { DashboardSpec } from '@shared/spec';
import { extractRefs } from '@shared/formulaLexer';
import { addrKey } from '@shared/a1';
import type { AgentCatalog, AgentPermissionRequest, RunSettingsView, SelectionItem } from '@shared/agents';
import { changedComponent, NO_PICKS, type Picks } from './lib/selection';

export interface Highlight {
  sheet: string;
  range: string;
  color: number;
}

export interface ChatItem {
  id: string;
  role: 'user' | 'assistant' | 'tool' | 'report' | 'error' | 'status' | 'result';
  text: string;
  tool?: { name: string; input: unknown; done: boolean; isError: boolean; summary?: string; startedAt: number; endedAt?: number };
  code?: string;
  at: number;
}

export interface State {
  workbook: WorkbookSummary | null;
  spec: DashboardSpec | null;
  history: HistoryState;
  agent: AgentStatus;
  chat: ChatItem[];
  revision: number;
  flash: { keys: Set<string>; nonce: number };
  selection: CellAddress | null;
  /** Formula text whose refs are highlighted (the draft while editing). */
  highlightSource: string | null;
  highlights: Highlight[];
  view: { kind: 'dashboard' } | { kind: 'sheet'; sheet: string };
  theme: 'light' | 'dark';
  /** Sheet views: the workbook's own colours on a light sheet surface, or the app's theme. */
  sheetColors: 'workbook' | 'app';
  /** Pending approval requests from Claude, oldest first. */
  confirms: ConfirmRequest[];
  rightTab: 'agent' | 'activity' | 'trace' | 'checks';
  /** Increments to ask the formula bar to take focus. */
  focusFormula: number;
  /** Increments to ask sheet views to scroll to the selection. */
  reveal: number;
  loading: boolean;
  /** Where opening a file has got to (main process; null when nothing is loading). */
  loadStatus: LoadStatus | null;
  openError: string | null;
  // ---- agents and highlight-to-agent (see lib/selection.ts, components/ChatPanel.tsx)
  /** What is selected on the dashboard, in a sheet view or in a chart. */
  picks: Picks;
  /** Context chips that go with the next message. */
  chips: SelectionItem[];
  /** Briefly highlight a component ("c:<id>") or range ("r:<sheet>!<range>"). */
  pulse: { key: string; nonce: number };
  /** Increments to focus the chat box. */
  focusComposer: number;
  composerHint: string | null;
  catalog: AgentCatalog | null;
  runSettings: RunSettingsView | null;
  /** ACP agents' permission requests, oldest first. */
  permissions: AgentPermissionRequest[];
  agentsOpen: boolean;
}

const initialTheme = (): 'light' | 'dark' => {
  const saved = localStorage.getItem('theme');
  if (saved === 'light' || saved === 'dark') return saved;
  return matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light';
};

const initialSheetColors = (): 'workbook' | 'app' => (localStorage.getItem('sheetColors') === 'app' ? 'app' : 'workbook');

let state: State = {
  workbook: null,
  spec: null,
  history: { canUndo: false, canRedo: false },
  agent: { state: 'idle', canResume: false, totalCostUsd: 0, mcpTransport: 'http' },
  chat: [],
  revision: 0,
  flash: { keys: new Set(), nonce: 0 },
  selection: null,
  highlightSource: null,
  highlights: [],
  view: { kind: 'dashboard' },
  theme: initialTheme(),
  sheetColors: initialSheetColors(),
  confirms: [],
  rightTab: 'agent',
  focusFormula: 0,
  reveal: 0,
  loading: false,
  loadStatus: null,
  openError: null,
  picks: NO_PICKS,
  chips: [],
  pulse: { key: '', nonce: 0 },
  focusComposer: 0,
  composerHint: null,
  catalog: null,
  runSettings: null,
  permissions: [],
  agentsOpen: false,
};

/** Briefly highlight a component or range. */
export function pulseTarget(key: string): void {
  setState((s) => ({ pulse: { key, nonce: s.pulse.nonce + 1 } }));
}

const listeners = new Set<() => void>();
export function getState(): State {
  return state;
}
export function setState(patch: Partial<State> | ((s: State) => Partial<State>)): void {
  const p = typeof patch === 'function' ? patch(state) : patch;
  state = { ...state, ...p };
  if ('highlightSource' in p || 'selection' in p) state = { ...state, highlights: computeHighlights(state) };
  listeners.forEach((l) => l());
}
export function subscribe(l: () => void): () => void {
  listeners.add(l);
  return () => listeners.delete(l);
}
export function useStore<T>(sel: (s: State) => T): T {
  return useSyncExternalStore(subscribe, () => sel(state));
}

function computeHighlights(s: State): Highlight[] {
  if (!s.highlightSource || !s.highlightSource.startsWith('=') || !s.selection) return [];
  return extractRefs(s.highlightSource, s.selection.sheet).map((r, i) => ({ sheet: r.sheet!, range: r.range, color: i % 8 }));
}

export function selectCell(addr: CellAddress | null, opts: { reveal?: boolean; formula?: string | null } = {}): void {
  setState((s) => ({
    selection: addr,
    highlightSource: opts.formula ?? null,
    reveal: opts.reveal ? s.reveal + 1 : s.reveal,
    view: opts.reveal && addr ? { kind: 'sheet', sheet: addr.sheet } : s.view,
  }));
}

export function isFlashing(sheet: string, ref: string): boolean {
  return state.flash.keys.has(addrKey(sheet, ref));
}

// ---------- agent events -> chat items ----------
let seq = 0;
export function applyAgentEvent(e: AgentEvent, live = true): void {
  const now = Date.now();
  setState((s) => {
    const chat = [...s.chat];
    const lastAssistantIdx = (messageId: string) => chat.findIndex((c) => c.role === 'assistant' && c.id === `a:${messageId}`);
    switch (e.kind) {
      case 'user':
        chat.push({ id: `u${seq++}`, role: 'user', text: e.text, at: now });
        break;
      case 'text-delta': {
        const i = lastAssistantIdx(e.messageId);
        if (i >= 0) chat[i] = { ...chat[i], text: chat[i].text + e.text };
        else chat.push({ id: `a:${e.messageId}`, role: 'assistant', text: e.text, at: now });
        break;
      }
      case 'text': {
        const i = lastAssistantIdx(e.messageId);
        if (i >= 0) chat[i] = { ...chat[i], text: e.text };
        else chat.push({ id: `a:${e.messageId}`, role: 'assistant', text: e.text, at: now });
        break;
      }
      case 'tool-start': {
        if (e.name === 'report') {
          const summary = (e.input as { summary?: string })?.summary ?? '';
          chat.push({ id: `r:${e.id}`, role: 'report', text: summary, at: now });
        }
        chat.push({ id: `t:${e.id}`, role: 'tool', text: e.name, tool: { name: e.name, input: e.input, done: false, isError: false, startedAt: now }, at: now });
        break;
      }
      case 'tool-end': {
        const i = chat.findIndex((c) => c.id === `t:${e.id}`);
        if (i >= 0) chat[i] = { ...chat[i], tool: { ...chat[i].tool!, done: true, isError: e.isError, summary: e.summary, endedAt: now } };
        // A tool call that changed a component highlights it briefly.
        const changed = live && i >= 0 && !e.isError ? changedComponent(chat[i].tool!.name, chat[i].tool!.input, e.summary) : null;
        if (changed) queueMicrotask(() => pulseTarget(`c:${changed}`));
        break;
      }
      case 'error':
        chat.push({ id: `e${seq++}`, role: 'error', text: e.message, code: e.code, at: now });
        break;
      case 'result':
        chat.push({
          id: `res${seq++}`,
          role: 'result',
          text: [e.isError ? 'Stopped' : 'Done', e.numTurns ? `${e.numTurns} turns` : '', e.durationMs ? `${(e.durationMs / 1000).toFixed(0)}s` : '', e.costUsd !== undefined ? `$${e.costUsd.toFixed(2)}` : '', e.permissionDenials ? `${e.permissionDenials} denied` : ''].filter(Boolean).join(' · '),
          at: now,
        });
        break;
      case 'status':
        chat.push({ id: `s${seq++}`, role: 'status', text: e.text, at: now });
        break;
      case 'session':
        if (live) chat.push({ id: `s${seq++}`, role: 'status', text: `Session ${e.sessionId.slice(0, 8)} · ${e.model ?? 'default model'}`, at: now });
        break;
      default:
        break;
    }
    return { chat };
  });
}

/**
 * Why the workbook cannot be edited right now (still loading, or too large to recalculate), or
 * null. Controls that need the calculation engine are disabled with this as their reason.
 */
export function useReadOnly(): { kind: 'loading' | 'too-large'; reason: string; short: string } | null {
  const ro = useStore((s) => s.workbook?.readOnly ?? null);
  if (!ro) return null;
  return { ...ro, short: ro.kind === 'loading' ? 'Available once the workbook has loaded' : 'Unavailable: too large to recalculate in NextCell' };
}
