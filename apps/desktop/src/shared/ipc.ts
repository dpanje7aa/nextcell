/** Typed IPC surface between main and the sandboxed renderer. */
import type {
  CellData, CellValue, SheetInfo, ParityReport, ParityStatus, VbaModule, DefinedName, CellAddress, WorkbookStyles, SheetLayout, RangeStyles, FormattingIssue,
  CellStyle, ConditionalCellFormat, BorderSide, SaveLoss,
} from '@contract';
import type { DashboardSpec, LayoutItem, NewComponentInput, ComponentSpec } from './spec';
import type { AgentCatalog, AgentPermissionClosed, AgentPermissionRequest, AgentTestResult, BackendKind, CustomAgentInput, RunSettings, RunSettingsView, SelectionItem } from './agents';
export type * from './agents';

export type {
  CellData, CellValue, SheetInfo, ParityReport, ParityStatus, VbaModule, DefinedName, CellAddress, WorkbookStyles, SheetLayout, RangeStyles, FormattingIssue,
  CellStyle, ConditionalCellFormat, BorderSide, SaveLoss,
};

/** Normalised agent stream event (see main/agent/ndjson.ts). */
export type AgentEvent =
  | { kind: 'session'; sessionId: string; model?: string; tools?: string[]; mcpServers?: { name: string; status: string }[] }
  | { kind: 'status'; text: string }
  | { kind: 'text-delta'; messageId: string; text: string }
  | { kind: 'text'; messageId: string; text: string }
  | { kind: 'user'; text: string }
  | { kind: 'tool-start'; id: string; name: string; input: unknown }
  | { kind: 'tool-end'; id: string; name?: string; isError: boolean; summary: string }
  | { kind: 'rate-limit'; status: string; resetsAt?: number; detail?: string }
  | {
      kind: 'result';
      isError: boolean;
      subtype: string;
      costUsd?: number;
      durationMs?: number;
      numTurns?: number;
      permissionDenials: number;
      text?: string;
    }
  | { kind: 'error'; code: AgentErrorCode; message: string }
  | { kind: 'exit'; code: number | null };

export type AgentErrorCode = 'cli-missing' | 'logged-out' | 'rate-limited' | 'budget' | 'crashed' | 'mcp' | 'unknown';

export type AgentState = 'idle' | 'starting' | 'running' | 'error';

export interface AgentStatus {
  state: AgentState;
  sessionId?: string;
  canResume: boolean;
  totalCostUsd: number;
  error?: { code: AgentErrorCode; message: string };
  mcpTransport: 'http' | 'stdio';
  /** The agent the next (or current) turn runs on. */
  agentId?: string;
  agentName?: string;
  backend?: BackendKind;
  /** true: the agent has only the workbook tools (native Claude backend). */
  lockedDown?: boolean;
  /** Who receives workbook content sent to this agent, as far as the app can tell. */
  dataGoesTo?: string;
  model?: string;
  effort?: string;
}

export interface WorkbookSummary {
  id: string;
  path: string;
  fileName: string;
  sheets: SheetInfo[];
  definedNames: DefinedName[];
  coreKind: 'real' | 'fake';
  /** Set when the fake (test) core is in use: the numbers are canned test data. */
  coreNote?: string;
  /** SHA-256 of the file's bytes as opened. */
  contentHash: string;
  /** The saved dashboard/session were built against different file contents. */
  stale: StaleInfo | null;
  /** Parity of the file as opened (computed once per file hash; not re-run after edits). */
  parity: {
    total: number;
    issues: number;
    unsupported: string[];
    counts: Record<ParityStatus, number>;
    /** Mismatches within the old looser tolerance; included in counts.mismatch (0 when the core does not report them). */
    nearMatch: number;
    /** Cells of array formulas, each compared and included in total. */
    arrayCells: number;
    /** Sheets the engine does not load (Excel 4 macro, dialog, chart sheets): not evaluated. */
    unsupportedSheets: Array<{ name: string; kind: string; formulaCount: number }>;
    /** Plain-language caveats about the values saved in the file. */
    caveats: string[];
  };
  /** The core reports workbook formatting (styles, layout, conditional formats). */
  styles: boolean;
  /** Distinct cells whose input differs from the file as opened. */
  editedCells: number;
  vba: { modules: number; procedures: number };
  // ---- building and saving (see main/session.ts, main/draft.ts)
  /** A new workbook that has never been saved (path is empty). */
  isNew?: boolean;
  /** What summary.parity was checked against: the file as opened, nothing (new workbook), or the file NextCell last saved. */
  parityBasis?: 'file' | 'new' | 'saved';
  /** The accepted workbook has changes that are not in a saved file. */
  dirty?: boolean;
  /** Increments when formatting or layout changes (sheet views re-read styles). */
  formatRevision?: number;
  /** The core can build and save (applyOps, savePreview). */
  canBuild?: boolean;
  /** The agent's changes waiting for review, or null. */
  draft?: DraftInfo | null;
  /** New workbooks only, set by the user: agent changes skip the draft. */
  autoAccept?: boolean;
  /**
   * The workbook shown is read-only: 'loading' while the full workbook loads and is verified
   * (the values Excel saved are shown), 'too-large' when it cannot be recalculated in NextCell at
   * all. reason is a short plain-language sentence for disabled controls.
   */
  readOnly?: { kind: 'loading' | 'too-large'; reason: string } | null;
}

/** Where opening a file has got to (push 'load-progress'; null when nothing is loading). */
export interface LoadStatus {
  path: string;
  fileName: string;
  phase: 'unzip' | 'read' | 'engine' | 'calculate' | 'verify';
  /** 1-based; steps is 5 (four engine steps, then the check against the saved values). */
  step: number;
  steps: number;
  /** The step in plain words, e.g. "calculating formulas". */
  label: string;
}

/** The agent's unaccepted changes (main/draft.ts). */
export interface DraftInfo {
  /** Change sets (one per agent tool call). */
  changes: number;
  /** Distinct cells the draft writes. */
  cells: number;
  /** Sheets the draft adds or changes. */
  sheets: number;
  /** Draft cells per sheet (draft sheet names), for highlighting; capped per sheet. */
  cellsBySheet: Record<string, string[]>;
  /** The draft's sheets (accepted sheets plus the ones the agent added, minus deleted ones). */
  draftSheets: SheetInfo[];
  /** Accepted sheets the draft deletes or renames away. */
  removedSheets: string[];
  /** Change sets dropped because they no longer applied. */
  notes: string[];
}

export interface DraftChangeView {
  id: number;
  label: string;
  at: number;
  cells: number;
  steps: string[];
}

export interface DraftReviewCell {
  ref: string;
  /** Accepted content, null when empty (or the sheet is new). */
  old: { formatted: string; formula?: string } | null;
  /** Draft content, null when the draft clears the cell. */
  new: { formatted: string; formula?: string; error?: boolean } | null;
  /** Change sets that wrote the cell. */
  changes: number[];
}

export interface DraftReview {
  changes: DraftChangeView[];
  sheets: Array<{ sheet: string; isNew: boolean; cells: DraftReviewCell[]; total: number }>;
  removedSheets: string[];
  /** Cells listed / written in all. */
  listed: number;
  total: number;
  notes: string[];
}

/** What the save dialog shows before anything is written. */
export interface SavePrepare {
  isNew: boolean;
  fileName: string;
  path: string;
  /** Exactly what saving this workbook as .xlsx would drop or change (from a trial save read back). */
  losses: SaveLoss[];
  /** The source has macros: only a macro-free copy can be saved, never over the original. */
  macroEnabled: boolean;
  /** Overwriting the opened file is offered (an .xlsx that is not new). */
  canOverwrite: boolean;
  /** NextCell itself wrote the current path in this session (Save may write there again). */
  ownPath: boolean;
  /** Draft changes that a save would not include. */
  draftChanges: number;
  formulaCells: number;
}

export interface SaveOutcome {
  path: string;
  fileName: string;
  /** Read back with calc-core's own reader: cells and formulas compared, package checks. */
  cellsCompared: number;
  formulaCells: number;
  /** Parity of the saved file, recomputed in a separate engine process. */
  parity: { total: number; match: number; issues: number };
}

export interface StaleInfo {
  /** changed: the saved hash differs; unverified: the dashboard predates content hashing. */
  reason: 'changed' | 'unverified';
  savedHash?: string;
  /** The saved Claude conversation will not be resumed. */
  hadSession: boolean;
}

export interface CellPatch {
  /** Every cell whose computed value changed (qualified). */
  changed: CellAddress[];
  revision: number;
  /** Distinct cells whose input differs from the file as opened. */
  editedCells: number;
}

/** The agent asks to change a cell; the user must allow it. */
export interface ConfirmRequest {
  id: string;
  kind: 'set-cell';
  sheet: string;
  ref: string;
  /** The cell as it is now. */
  current: { formatted: string; formula?: string; empty: boolean };
  /** What the agent wants to type into the cell. */
  input: string;
  requestedAt: number;
}

/** Requests that no longer wait for an answer. */
export interface ConfirmClosed {
  ids: string[];
  reason: 'allowed' | 'denied' | 'run-stopped' | 'workbook-closed' | 'window-closed';
}

export interface HistoryState {
  canUndo: boolean;
  canRedo: boolean;
  undoLabel?: string;
  redoLabel?: string;
}

export interface ResolvedBinding {
  sheet: string;
  range: string;
}

export interface RendererApi {
  openDialog(): Promise<WorkbookSummary | null>;
  openPath(path: string): Promise<WorkbookSummary>;
  getPathForFile(file: File): string;
  getState(): Promise<{ workbook: WorkbookSummary | null; spec: DashboardSpec | null; history: HistoryState; agent: AgentStatus; revision: number; confirms: ConfirmRequest[]; loadStatus: LoadStatus | null }>;
  getCells(sheet: string, range: string): Promise<CellData[][]>;
  getCell(sheet: string, ref: string): Promise<CellData>;
  /** Resolve a binding ref (qualified range, sheet name or defined name). */
  resolve(ref: string): Promise<ResolvedBinding | null>;
  /** coalesce: merge into the previous undo step for the same cell (slider drags). */
  setCell(sheet: string, ref: string, input: string, opts?: { coalesce?: boolean }): Promise<{ changed: CellAddress[] }>;
  /** Text labels next to a binding as the workbook is now (row label, column header, or a range's header row). */
  bindingLabel(ref: string): Promise<string>;
  /** Answer the "this file changed" banner. rebuild clears the dashboard and starts a fresh Claude session. */
  resolveStale(choice: 'keep' | 'rebuild'): Promise<void>;
  trace(sheet: string, ref: string, direction: 'precedents' | 'dependents'): Promise<CellAddress[]>;
  /** The parity report of the file as opened (cached; edits do not re-run it). */
  parityReport(): Promise<ParityReport>;
  /** Workbook formatting; null when the core does not report it (render plain). */
  workbookStyles(): Promise<WorkbookStyles | null>;
  sheetLayout(sheet: string): Promise<SheetLayout | null>;
  /** Style ids and live conditional formats for a (visible) range. */
  getStyles(sheet: string, range: string): Promise<RangeStyles | null>;
  /** Formatting that is not reproduced (unsupported conditional formats, drawings, ...). */
  formattingIssues(): Promise<FormattingIssue[]>;
  /** Change a component's options (undoable), e.g. a table's style. */
  updateComponent(id: string, patch: Record<string, unknown>): Promise<ComponentSpec>;
  vbaInventory(): Promise<VbaModule[]>;
  updateLayout(layout: LayoutItem[]): Promise<void>;
  addComponent(input: NewComponentInput): Promise<ComponentSpec>;
  removeComponent(id: string): Promise<void>;
  undo(): Promise<void>;
  redo(): Promise<void>;
  agentStart(prompt?: string): Promise<void>;
  /** context: what the user selected (components, ranges, chart points, quotes), sent ahead of the message. */
  agentSend(text: string, context?: SelectionItem[]): Promise<void>;
  /** Agents found on this Mac, the ACP registry, custom agents. */
  agentCatalog(): Promise<AgentCatalog>;
  agentRediscover(): Promise<AgentCatalog>;
  agentSaveCustom(input: CustomAgentInput): Promise<AgentCatalog>;
  agentRemoveCustom(id: string): Promise<AgentCatalog>;
  agentSetDefault(id: string): Promise<AgentCatalog>;
  /** Handshake and session creation only; never sends a prompt. */
  agentTest(id: string): Promise<AgentTestResult>;
  /** The user confirmed once that this agent may use its own tools. */
  agentConfirmUnlocked(id: string): Promise<void>;
  agentRunSettings(): Promise<RunSettingsView>;
  agentSetRunSettings(patch: RunSettings, scope: 'workbook' | 'default'): Promise<RunSettingsView>;
  agentClearWorkbookOverride(): Promise<RunSettingsView>;
  agentSetUserSkillEnabled(id: string, on: boolean): Promise<RunSettingsView>;
  /** Answer an ACP agent's permission request; null = deny. */
  respondPermission(id: string, optionId: string | null): void;
  agentStop(): Promise<void>;
  agentHistory(): Promise<AgentEvent[]>;
  respondConfirm(id: string, ok: boolean): void;
  // ---- building and saving
  /** An empty workbook with one sheet. null: the user kept the current workbook (unsaved changes). */
  newWorkbook(): Promise<WorkbookSummary | null>;
  /** Trial save: what a save would drop, and which choices apply. */
  savePrepare(): Promise<SavePrepare>;
  /** copy: ask where (native dialog); overwrite: the opened .xlsx; same: the file NextCell last saved. null = cancelled. */
  saveCommit(choice: 'copy' | 'overwrite' | 'same'): Promise<SaveOutcome | null>;
  draftReview(): Promise<DraftReview | null>;
  /** Accept all change sets, or the listed ones (one undo step). */
  draftAccept(ids?: number[]): Promise<void>;
  draftDiscard(ids?: number[]): Promise<void>;
  /** New workbooks only; the user's choice (the agent cannot set it). */
  setAutoAccept(on: boolean): Promise<void>;
  /** Range to show for a sheet in a sheet tab (view 'draft': the agent's draft). */
  sheetRange(sheet: string, view?: 'draft'): Promise<ResolvedBinding | null>;
  /** Reads of the agent's draft for sheet views (same shapes as getCells / getStyles / sheetLayout / workbookStyles). */
  draftCells(sheet: string, range: string): Promise<CellData[][]>;
  draftStyles(sheet: string, range: string): Promise<RangeStyles | null>;
  draftLayout(sheet: string): Promise<SheetLayout | null>;
  draftWorkbookStyles(): Promise<WorkbookStyles | null>;
  setTheme(theme: 'light' | 'dark' | 'system'): void;
  on(channel: 'spec', cb: (spec: DashboardSpec) => void): () => void;
  on(channel: 'cells', cb: (patch: CellPatch) => void): () => void;
  on(channel: 'history', cb: (h: HistoryState) => void): () => void;
  on(channel: 'workbook', cb: (w: WorkbookSummary | null) => void): () => void;
  on(channel: 'agent-event', cb: (e: AgentEvent) => void): () => void;
  on(channel: 'agent-status', cb: (s: AgentStatus) => void): () => void;
  on(channel: 'confirm', cb: (r: ConfirmRequest) => void): () => void;
  on(channel: 'confirm-closed', cb: (c: ConfirmClosed) => void): () => void;
  on(channel: 'focus-cell', cb: (a: CellAddress) => void): () => void;
  /** The calc engine process died; the message says what happened. */
  on(channel: 'engine-error', cb: (message: string) => void): () => void;
  /** Progress of opening a file (null when it finished, failed or was cancelled). */
  on(channel: 'load-progress', cb: (s: LoadStatus | null) => void): () => void;
  on(channel: 'agent-permission', cb: (r: AgentPermissionRequest) => void): () => void;
  on(channel: 'agent-permission-closed', cb: (c: AgentPermissionClosed) => void): () => void;
  on(channel: 'agent-catalog', cb: (c: AgentCatalog) => void): () => void;
  /** File menu: new / save / save-as (the renderer runs the dialogs). */
  on(channel: 'file-command', cb: (cmd: 'new' | 'save' | 'save-as') => void): () => void;
}

export const PUSH_CHANNELS = ['spec', 'cells', 'history', 'workbook', 'agent-event', 'agent-status', 'confirm', 'confirm-closed', 'focus-cell', 'engine-error', 'load-progress', 'agent-permission', 'agent-permission-closed', 'agent-catalog', 'file-command'] as const;
export type PushChannel = (typeof PUSH_CHANNELS)[number];
