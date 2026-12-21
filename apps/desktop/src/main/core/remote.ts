/**
 * The main process's view of the calc core. Each workbook lives in its own
 * child process (see worker.ts); every call is async. If the child dies (for
 * example IronCalc aborting on a malformed file) the pending calls reject
 * with a readable message and the app keeps running. Electron-free so it can
 * be unit tested with a plain Node child.
 */
import { basename } from 'node:path';
import type {
  CalcCore, CellAddress, LoadProgress, CellData, CellState, DefinedName, FormattingIssue, OpsResult, ParityReport, RangeStyles, SavePreview, SaveVerification, SetCellResult,
  SheetInfo, SheetLayout, UnsupportedSheet, VbaModule, Workbook, WorkbookOp, WorkbookProvenance, WorkbookSnapshot, WorkbookStyles,
} from '@contract';
import type { EngineEstimate, FromWorker, LoadResult, RemoteMethod, ToWorker } from './protocol';

export type { EngineEstimate } from './protocol';

/** Async workbook handle. Sheet list and defined names are cached so binding resolution stays synchronous. */
export interface EngineWorkbook {
  readonly id: string;
  readonly path: string;
  readonly coreKind: 'real' | 'fake';
  readonly coreNote?: string;
  /** Engine process id (diagnostics and tests); undefined in-process. */
  readonly pid?: number;
  /** The read-only view of the file as saved (previewWorkbook): reads work, everything else throws. */
  readonly preview: boolean;
  /** V8 heap limit of the engine process in MB (undefined in-process). */
  readonly heapLimitMB?: number;
  getSheets(): SheetInfo[];
  definedNames(): DefinedName[];
  getCell(sheet: string, ref: string): Promise<CellData>;
  getCells(sheet: string, range: string): Promise<CellData[][]>;
  setCell(sheet: string, ref: string, input: string): Promise<SetCellResult>;
  recalc(): Promise<void>;
  /** depth defaults to 1 here (the core's own default is the full closure). */
  precedents(sheet: string, ref: string, depth?: number): Promise<CellAddress[]>;
  dependents(sheet: string, ref: string, depth?: number): Promise<CellAddress[]>;
  parityReport(): Promise<ParityReport>;
  vbaInventory(): Promise<VbaModule[]>;
  exportPython(): Promise<string>;
  saveAs(path: string): Promise<void>;
  /** Optional workbook methods the core implements (the others answer null / []). ops: applyOps, snapshots, clone. */
  readonly supports: { cellState: boolean; styles: boolean; ops?: boolean };
  /** Exact cell content for undo; null when the core cannot capture it. */
  getCellState(sheet: string, ref: string): Promise<CellState | null>;
  /** Put back a state from getCellState (atomic like setCell). Throws when unsupported. */
  restoreCellState(sheet: string, ref: string, state: CellState): Promise<SetCellResult>;
  unsupportedSheets(): Promise<UnsupportedSheet[]>;
  provenance(): Promise<WorkbookProvenance | null>;
  workbookStyles(): Promise<WorkbookStyles | null>;
  sheetLayout(sheet: string): Promise<SheetLayout | null>;
  getStyles(sheet: string, range: string): Promise<RangeStyles | null>;
  formattingIssues(): Promise<FormattingIssue[]>;
  close(): void;
  /** Called once if the engine process dies after the workbook was loaded. */
  onLost(cb: (err: EngineCrashError) => void): void;
  // ---- building and saving (supports.ops)
  /** A new workbook that is not a file yet. */
  readonly isNew: boolean;
  /** Atomic batch of edits. undoId names the state before it (kept in the engine process). */
  applyOps(ops: WorkbookOp[]): Promise<OpsResult & { undoId?: number }>;
  /** Put back a state named by an undoId; the answer's undoId names the state it replaced (redo). */
  restoreSnapshot(undoId: number): Promise<OpsResult & { undoId?: number }>;
  /** Free undo states that history no longer holds. */
  dropSnapshots(ids: number[]): void;
  savePreview(): Promise<SavePreview>;
  verifySaved(path: string): Promise<SaveVerification>;
  /** Independent copy in the same engine process (the agent's draft); close() frees only the copy. */
  clone(): Promise<EngineWorkbook>;
}

export interface LoadOpts {
  /** Each load step as it starts (counts as a sign of life for the watchdog). */
  onProgress?: (p: LoadProgress) => void;
  /** Aborting kills the engine process; the load rejects with OpenCancelledError. */
  signal?: AbortSignal;
}

export interface PreviewOpts {
  signal?: AbortSignal;
  /** Called once, before the preview is read, with the file's sizes (null: the core cannot estimate). */
  onEstimate?: (e: EngineEstimate | null) => void;
}

export interface EngineCore {
  loadWorkbook(path: string, opts?: LoadOpts): Promise<EngineWorkbook>;
  /** The read-only view of the file as saved; null when the core has none. */
  previewWorkbook?(path: string, opts?: PreviewOpts): Promise<EngineWorkbook | null>;
  /** An empty workbook with one sheet (not a file until saved). */
  newWorkbook?(): Promise<EngineWorkbook>;
}

/** A load was given up because another open, a new workbook or a close replaced it. */
export class OpenCancelledError extends Error {
  constructor() {
    super('Opening was cancelled.');
    this.name = 'OpenCancelledError';
  }
}

type DistributiveOmit<T, K extends PropertyKey> = T extends unknown ? Omit<T, K> : never;

export class EngineCrashError extends Error {
  constructor(
    message: string,
    readonly exitCode: number | null,
    readonly engineMessage?: string,
    /** The process's stderr says V8 ran out of heap. */
    readonly outOfMemory = false,
  ) {
    super(message);
    this.name = 'EngineCrashError';
  }
}

/** Minimal child-process surface (Electron utilityProcess or Node child_process). */
export interface ChildHandle {
  send(msg: ToWorker): void;
  onMessage(cb: (msg: FromWorker) => void): void;
  onExit(cb: (code: number | null) => void): void;
  onStderr(cb: (chunk: string) => void): void;
  kill(): void;
  readonly pid?: number;
}
/** What an engine process is for (the Electron spawner sizes the heap by it). */
export type EngineRole = 'load' | 'preview' | 'new' | 'verify';
export type SpawnEngine = (role?: EngineRole) => ChildHandle;

export interface RemoteOptions {
  /** Opening a file (default 10 min). */
  loadTimeoutMs?: number;
  /** Quick reads: cells, traces (default 2 min). */
  callTimeoutMs?: number;
  /** Parity, VBA, edits, export (default 15 min). */
  heavyTimeoutMs?: number;
}

/** Pull the Rust panic message out of the child's stderr, if there is one. */
export function panicMessage(stderr: string): string | undefined {
  const m = /panicked at ([^\n]+):\n([^\n]+)/.exec(stderr);
  if (m) return `${m[2].trim()} (${m[1].trim()})`;
  const fatal = /fatal runtime error: ([^\n]+)/.exec(stderr);
  return fatal?.[1]?.trim();
}

/**
 * V8's out-of-memory report on stderr. Node prints "FATAL ERROR: Reached heap limit Allocation
 * failed - JavaScript heap out of memory"; an Electron utility process prints "OOM error in V8:
 * ... Allocation failed - JavaScript heap out of memory" and exits with code 5.
 */
export function isOutOfMemory(stderr: string): boolean {
  return /JavaScript heap out of memory|Reached heap limit|OOM error in V8|Allocation failed/i.test(stderr);
}

function exitText(code: number | null): string {
  if (code === 134 || code === 6) return `aborted, exit code ${code}`;
  return code === null ? 'killed' : `exit code ${code}`;
}

type Reply = Extract<FromWorker, { ok: true }>;

interface Pending {
  resolve(v: Reply): void;
  reject(e: Error): void;
  timeoutMs: number;
  what: string;
  progress?: (p: LoadProgress) => void;
}

class Connection {
  /** In send order; the engine answers strictly in order, so the first entry is the one it is working on. */
  private pending = new Map<number, Pending>();
  private seq = 1;
  private stderr = '';
  private dead = false;
  private watchdog: NodeJS.Timeout | null = null;
  private watched = 0;
  private exitListeners: ((err: EngineCrashError) => void)[] = [];
  closing = false;
  loaded = false;

  constructor(
    private child: ChildHandle,
    private fileName: string,
    private describeCrash: (phase: 'load' | 'call', detail: string) => string,
  ) {
    child.onMessage((msg) => {
      const p = this.pending.get(msg.id);
      if (!p) return;
      if ('progress' in msg) {
        // A long load reports each step: progress shows the engine is alive, so the timer restarts.
        if (this.watched === msg.id) {
          this.watched = 0;
          this.arm();
        }
        p.progress?.(msg.progress);
        return;
      }
      this.pending.delete(msg.id);
      this.arm();
      if (msg.ok) p.resolve(msg);
      else p.reject(new Error(msg.error));
    });
    child.onStderr((s) => {
      this.stderr = (this.stderr + s).slice(-8000);
    });
    child.onExit((code) => this.died(code));
  }

  /**
   * Time only the request the engine is busy with (a quick read queued behind a
   * long parity check must not count the wait). A hung engine blocks every later
   * call, so on expiry it is killed and the workbook reported lost.
   */
  private arm(): void {
    const head = this.pending.entries().next();
    if (head.done) {
      if (this.watchdog) clearTimeout(this.watchdog);
      this.watchdog = null;
      this.watched = 0;
      return;
    }
    const [id, p] = head.value;
    if (this.watched === id) return;
    if (this.watchdog) clearTimeout(this.watchdog);
    this.watched = id;
    this.watchdog = setTimeout(() => {
      this.died(null, `no answer to ${p.what} within ${Math.round(p.timeoutMs / 1000)}s`);
      this.child.kill();
    }, p.timeoutMs);
  }

  private died(code: number | null, reason?: string): void {
    if (this.dead) return;
    this.dead = true;
    if (this.watchdog) clearTimeout(this.watchdog);
    const engineMessage = panicMessage(this.stderr);
    const oom = !reason && isOutOfMemory(this.stderr);
    const detail = reason ?? `${exitText(code)}${oom ? ': out of memory' : engineMessage ? `: ${engineMessage}` : ''}`;
    const err = new EngineCrashError(this.describeCrash(this.loaded ? 'call' : 'load', detail), code, engineMessage, oom);
    for (const p of this.pending.values()) p.reject(err);
    this.pending.clear();
    if (!this.closing && this.loaded) this.exitListeners.forEach((l) => l(err));
  }

  onLost(cb: (err: EngineCrashError) => void): void {
    this.exitListeners.push(cb);
  }

  request(msg: DistributiveOmit<ToWorker, 'id'>, timeoutMs: number, what: string, progress?: (p: LoadProgress) => void): Promise<Reply> {
    if (this.dead) return Promise.reject(new EngineCrashError(`The calculation engine for ${this.fileName} is no longer running. Reopen the workbook.`, null));
    const id = this.seq++;
    return new Promise((resolve, reject) => {
      this.pending.set(id, { resolve, reject, timeoutMs, what, progress });
      this.arm();
      this.child.send({ ...msg, id } as ToWorker);
    });
  }

  close(reason: Error = new Error('Workbook closed')): void {
    if (this.closing) return;
    this.closing = true;
    this.dead = true;
    if (this.watchdog) clearTimeout(this.watchdog);
    for (const p of this.pending.values()) p.reject(reason);
    this.pending.clear();
    this.child.kill();
  }
}

/** Reads that should be quick; everything else (parity, edits that recalc, export) may take minutes on big models. */
const QUICK: ReadonlySet<RemoteMethod> = new Set(['getSheets', 'getCell', 'getCells', 'definedNames', 'precedents', 'dependents', 'getCellState', 'sheetLayout', 'getStyles', 'provenance', 'unsupportedSheets']);

export function createRemoteCore(spawn: SpawnEngine, opts: RemoteOptions = {}): EngineCore {
  const loadTimeout = opts.loadTimeoutMs ?? 600_000;
  const callTimeout = opts.callTimeoutMs ?? 120_000;
  const heavyTimeout = opts.heavyTimeoutMs ?? 900_000;
  type StartMsg = { op: 'load'; path: string; progress?: boolean } | { op: 'new' } | { op: 'preview'; path: string };
  const start = async (msg: StartMsg, fileName: string, opts: LoadOpts & PreviewOpts = {}): Promise<EngineWorkbook | null> => {
    const { signal } = opts;
    if (signal?.aborted) throw new OpenCancelledError();
    const child = spawn(msg.op === 'new' ? 'new' : msg.op === 'preview' ? 'preview' : opts.onProgress ? 'load' : 'verify');
    const conn = new Connection(child, fileName, (phase, detail) =>
      phase === 'load'
        ? msg.op === 'new'
          ? `Could not create a new workbook: the calculation engine stopped (${detail}).`
          : `Could not open ${fileName}: the calculation engine crashed while reading it (${detail}). The file is probably damaged or uses something the engine cannot read. NextCell is still running; try re-saving the file in Excel.`
        : `The calculation engine stopped while working on ${fileName} (${detail}). NextCell is still running; reopen the workbook to continue.`,
    );
    // Only until the workbook is handed over: a late abort must not kill a workbook in use.
    const onAbort = () => conn.close(new OpenCancelledError());
    signal?.addEventListener('abort', onAbort, { once: true });
    let info: LoadResult | null;
    try {
      if (msg.op === 'preview') {
        // Answered before the preview (the engine handles requests in order).
        void conn.request({ op: 'estimate', path: msg.path }, callTimeout, 'size estimate').then(
          (r) => opts.onEstimate?.(r.result as EngineEstimate | null),
          () => opts.onEstimate?.(null),
        );
      }
      info = (await conn.request(msg, loadTimeout, msg.op === 'new' ? 'new workbook' : msg.op === 'preview' ? 'preview' : 'open', opts.onProgress)).result as LoadResult | null;
    } catch (err) {
      conn.close();
      throw err;
    } finally {
      signal?.removeEventListener('abort', onAbort);
    }
    if (!info) {
      conn.close();
      return null;
    }
    conn.loaded = true;
    return remoteWorkbook(conn, child.pid, info, 0, { callTimeout, heavyTimeout });
  };
  return {
    loadWorkbook: async (path, opts = {}) => (await start({ op: 'load', path, ...(opts.onProgress ? { progress: true } : {}) }, basename(path), opts))!,
    previewWorkbook: (path, opts = {}) => start({ op: 'preview', path }, basename(path), opts),
    newWorkbook: async () => (await start({ op: 'new' }, 'the new workbook'))!,
  };
}

function remoteWorkbook(conn: Connection, pid: number | undefined, info: LoadResult, handle: number, t: { callTimeout: number; heavyTimeout: number }): EngineWorkbook {
  let sheets = info.sheets;
  let names = info.definedNames;
  let closed = false;
  const target = handle ? { target: handle } : {};
  const call = async <T>(method: RemoteMethod, ...args: unknown[]): Promise<T> => {
    const res = await conn.request({ op: 'call', method, args, ...target }, QUICK.has(method) ? t.callTimeout : t.heavyTimeout, method);
    if (res.sheets) sheets = res.sheets;
    if (res.definedNames) names = res.definedNames;
    return res.result as T;
  };
  const supports = { ops: false, ...info.supports };
  return {
    id: info.id,
    path: info.path,
    coreKind: info.coreKind,
    coreNote: info.coreNote,
    pid,
    isNew: info.isNew === true,
    preview: info.preview === true,
    heapLimitMB: info.heapLimitMB,
    getSheets: () => sheets,
    definedNames: () => names,
    getCell: (s, r) => call('getCell', s, r),
    getCells: (s, r) => call('getCells', s, r),
    setCell: (s, r, i) => call('setCell', s, r, i),
    recalc: () => call('recalc'),
    precedents: (s, r, d = 1) => call('precedents', s, r, d),
    dependents: (s, r, d = 1) => call('dependents', s, r, d),
    parityReport: () => call('parityReport'),
    vbaInventory: () => call('vbaInventory'),
    exportPython: () => call('exportPython'),
    saveAs: (p) => call('saveAs', p),
    supports,
    getCellState: (s, r) => call('getCellState', s, r),
    restoreCellState: async (s, r, st) => {
      if (!supports.cellState) throw new Error('This engine cannot restore cell states');
      return call('restoreCellState', s, r, st);
    },
    unsupportedSheets: async () => (await call<UnsupportedSheet[] | null>('unsupportedSheets')) ?? [],
    provenance: () => call('provenance'),
    workbookStyles: () => call('workbookStyles'),
    sheetLayout: (s) => call('sheetLayout', s),
    getStyles: (s, r) => call('getStyles', s, r),
    formattingIssues: async () => (await call<FormattingIssue[] | null>('formattingIssues')) ?? [],
    applyOps: async (ops) => {
      if (!supports.ops) throw new Error('This calculation engine cannot build or restructure workbooks');
      return call('applyOps', ops);
    },
    restoreSnapshot: (id) => call('restoreSnapshot', id),
    dropSnapshots: (ids) => {
      if (ids.length) void conn.request({ op: 'drop-snapshots', ids }, t.callTimeout, 'free undo').catch(() => {});
    },
    savePreview: () => call('savePreview'),
    verifySaved: (p) => call('verifySaved', p),
    clone: async () => {
      const res = await conn.request({ op: 'clone', ...target }, t.heavyTimeout, 'copy workbook');
      const r = res.result as { handle: number; id: string };
      return remoteWorkbook(conn, pid, { ...info, id: r.id, sheets: res.sheets ?? sheets, definedNames: res.definedNames ?? names }, r.handle, t);
    },
    close: () => {
      if (closed) return;
      closed = true;
      if (handle) void conn.request({ op: 'dispose', target: handle }, t.callTimeout, 'close draft').catch(() => {});
      else conn.close();
    },
    onLost: (cb) => conn.onLost(cb),
  };
}

/** In-process adapter (unit tests): same async surface over a synchronous core. */
export function createLocalCore(core: CalcCore, coreKind: 'real' | 'fake' = 'fake'): EngineCore {
  const snaps = new Map<number, WorkbookSnapshot>();
  let nextSnap = 1;
  const keep = (res: OpsResult & { undo?: WorkbookSnapshot }) => {
    const { undo, ...rest } = res;
    let undoId: number | undefined;
    if (undo) snaps.set((undoId = nextSnap++), undo);
    return { ...rest, undoId };
  };
  const wrap = (wb: Workbook): EngineWorkbook => {
    let names = wb.definedNames();
    const a = async <T>(f: () => T): Promise<T> => f();
    const mut = async <T>(f: () => T): Promise<T> => {
      const r = f();
      names = wb.definedNames();
      return r;
    };
    const supports = { cellState: !!(wb.getCellState && wb.restoreCellState), styles: !!(wb.workbookStyles && wb.sheetLayout && wb.getStyles), ops: !!(wb.applyOps && wb.restoreSnapshot && wb.clone) };
    return {
      id: wb.id,
      path: wb.path,
      coreKind,
      isNew: wb.isNew === true,
      preview: wb.preview === true,
      getSheets: () => wb.getSheets(),
      definedNames: () => names,
      getCell: (s, r) => a(() => wb.getCell(s, r)),
      getCells: (s, r) => a(() => wb.getCells(s, r)),
      setCell: (s, r, i) => mut(() => wb.setCell(s, r, i)),
      recalc: () => a(() => wb.recalc()),
      precedents: (s, r, d = 1) => a(() => wb.precedents(s, r, d)),
      dependents: (s, r, d = 1) => a(() => wb.dependents(s, r, d)),
      parityReport: () => a(() => wb.parityReport()),
      vbaInventory: () => a(() => wb.vbaInventory()),
      exportPython: () => a(() => wb.exportPython()),
      saveAs: (p) => a(() => wb.saveAs(p)),
      supports,
      getCellState: (s, r) => a(() => wb.getCellState?.(s, r) ?? null),
      restoreCellState: (s, r, st) =>
        mut(() => {
          if (!wb.restoreCellState) throw new Error('This engine cannot restore cell states');
          return wb.restoreCellState(s, r, st);
        }),
      unsupportedSheets: () => a(() => wb.unsupportedSheets?.() ?? []),
      provenance: () => a(() => wb.provenance?.() ?? null),
      workbookStyles: () => a(() => wb.workbookStyles?.() ?? null),
      sheetLayout: (s) => a(() => wb.sheetLayout?.(s) ?? null),
      getStyles: (s, r) => a(() => wb.getStyles?.(s, r) ?? null),
      formattingIssues: () => a(() => wb.formattingIssues?.() ?? []),
      applyOps: (ops) =>
        mut(() => {
          if (!wb.applyOps) throw new Error('This calculation engine cannot build or restructure workbooks');
          return keep(wb.applyOps(ops, { returnUndo: true }));
        }),
      restoreSnapshot: (id) =>
        mut(() => {
          const snap = snaps.get(id);
          if (!snap || !wb.restoreSnapshot) throw new Error('That undo step is no longer available');
          return keep(wb.restoreSnapshot(snap, { returnUndo: true }));
        }),
      dropSnapshots: (ids) => ids.forEach((i) => snaps.delete(i)),
      savePreview: () =>
        a(() => {
          if (!wb.savePreview) throw new Error('This calculation engine cannot preview a save');
          return wb.savePreview();
        }),
      verifySaved: (p) =>
        a(() => {
          if (!wb.verifySaved) throw new Error('This calculation engine cannot verify a saved file');
          return wb.verifySaved(p);
        }),
      clone: () =>
        a(() => {
          if (!wb.clone) throw new Error('This calculation engine cannot copy a workbook');
          return wrap(wb.clone());
        }),
      close: () => wb.close(),
      onLost: () => {},
    };
  };
  const settle = (wb: Workbook, signal?: AbortSignal): EngineWorkbook => {
    if (!signal?.aborted) return wrap(wb);
    wb.close();
    throw new OpenCancelledError();
  };
  return {
    loadWorkbook: async (path, opts = {}) => {
      if (opts.signal?.aborted) throw new OpenCancelledError();
      return settle(await core.loadWorkbook(path, opts.onProgress ? { onProgress: opts.onProgress } : undefined), opts.signal);
    },
    previewWorkbook: async (path, opts = {}) => {
      if (opts.signal?.aborted) throw new OpenCancelledError();
      let est: EngineEstimate | null = null;
      try {
        est = core.estimateLoad?.(path) ?? null;
      } catch {
        /* the preview reports the file's problem */
      }
      opts.onEstimate?.(est);
      if (!core.previewWorkbook) return null;
      return settle(await core.previewWorkbook(path), opts.signal);
    },
    ...(core.newWorkbook ? { newWorkbook: async () => wrap(await core.newWorkbook!()) } : {}),
  };
}
