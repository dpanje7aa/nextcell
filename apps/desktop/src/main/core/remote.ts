/**
 * The main process's view of the calc core. Each workbook lives in its own
 * child process (see worker.ts); every call is async. If the child dies (for
 * example IronCalc aborting on a malformed file) the pending calls reject
 * with a readable message and the app keeps running. Electron-free so it can
 * be unit tested with a plain Node child.
 */
import { basename } from 'node:path';
import type {
  CalcCore, CellAddress, CellData, CellState, DefinedName, FormattingIssue, OpsResult, ParityReport, RangeStyles, SavePreview, SaveVerification, SetCellResult,
  SheetInfo, SheetLayout, UnsupportedSheet, VbaModule, Workbook, WorkbookOp, WorkbookProvenance, WorkbookSnapshot, WorkbookStyles,
} from '@contract';
import type { FromWorker, LoadResult, RemoteMethod, ToWorker } from './protocol';

/** Async workbook handle. Sheet list and defined names are cached so binding resolution stays synchronous. */
export interface EngineWorkbook {
  readonly id: string;
  readonly path: string;
  readonly coreKind: 'real' | 'fake';
  readonly coreNote?: string;
  /** Engine process id (diagnostics and tests); undefined in-process. */
  readonly pid?: number;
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

export interface EngineCore {
  loadWorkbook(path: string): Promise<EngineWorkbook>;
  /** An empty workbook with one sheet (not a file until saved). */
  newWorkbook?(): Promise<EngineWorkbook>;
}

type DistributiveOmit<T, K extends PropertyKey> = T extends unknown ? Omit<T, K> : never;

export class EngineCrashError extends Error {
  constructor(
    message: string,
    readonly exitCode: number | null,
    readonly engineMessage?: string,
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
export type SpawnEngine = () => ChildHandle;

export interface RemoteOptions {
  /** Opening a file (default 5 min). */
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

function exitText(code: number | null): string {
  if (code === 134 || code === 6) return `aborted, exit code ${code}`;
  return code === null ? 'killed' : `exit code ${code}`;
}

interface Pending {
  resolve(v: FromWorker & { ok: true }): void;
  reject(e: Error): void;
  timeoutMs: number;
  what: string;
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
    const detail = reason ?? `${exitText(code)}${engineMessage ? `: ${engineMessage}` : ''}`;
    const err = new EngineCrashError(this.describeCrash(this.loaded ? 'call' : 'load', detail), code, engineMessage);
    for (const p of this.pending.values()) p.reject(err);
    this.pending.clear();
    if (!this.closing && this.loaded) this.exitListeners.forEach((l) => l(err));
  }

  onLost(cb: (err: EngineCrashError) => void): void {
    this.exitListeners.push(cb);
  }

  request(msg: DistributiveOmit<ToWorker, 'id'>, timeoutMs: number, what: string): Promise<FromWorker & { ok: true }> {
    if (this.dead) return Promise.reject(new EngineCrashError(`The calculation engine for ${this.fileName} is no longer running. Reopen the workbook.`, null));
    const id = this.seq++;
    return new Promise((resolve, reject) => {
      this.pending.set(id, { resolve, reject, timeoutMs, what });
      this.arm();
      this.child.send({ ...msg, id } as ToWorker);
    });
  }

  close(): void {
    this.closing = true;
    this.dead = true;
    if (this.watchdog) clearTimeout(this.watchdog);
    for (const p of this.pending.values()) p.reject(new Error('Workbook closed'));
    this.pending.clear();
    this.child.kill();
  }
}

/** Reads that should be quick; everything else (parity, edits that recalc, export) may take minutes on big models. */
const QUICK: ReadonlySet<RemoteMethod> = new Set(['getSheets', 'getCell', 'getCells', 'definedNames', 'precedents', 'dependents', 'getCellState', 'sheetLayout', 'getStyles', 'provenance', 'unsupportedSheets']);

export function createRemoteCore(spawn: SpawnEngine, opts: RemoteOptions = {}): EngineCore {
  const loadTimeout = opts.loadTimeoutMs ?? 300_000;
  const callTimeout = opts.callTimeoutMs ?? 120_000;
  const heavyTimeout = opts.heavyTimeoutMs ?? 900_000;
  const start = async (msg: { op: 'load'; path: string } | { op: 'new' }, fileName: string): Promise<EngineWorkbook> => {
    const child = spawn();
    const conn = new Connection(child, fileName, (phase, detail) =>
      phase === 'load'
        ? msg.op === 'new'
          ? `Could not create a new workbook: the calculation engine stopped (${detail}).`
          : `Could not open ${fileName}: the calculation engine crashed while reading it (${detail}). The file is probably damaged or uses something the engine cannot read. NextCell is still running; try re-saving the file in Excel.`
        : `The calculation engine stopped while working on ${fileName} (${detail}). NextCell is still running; reopen the workbook to continue.`,
    );
    let info: LoadResult;
    try {
      info = (await conn.request(msg, loadTimeout, msg.op === 'new' ? 'new workbook' : 'open')).result as LoadResult;
    } catch (err) {
      conn.close();
      throw err;
    }
    conn.loaded = true;
    return remoteWorkbook(conn, child.pid, info, 0, { callTimeout, heavyTimeout });
  };
  return {
    loadWorkbook: (path: string) => start({ op: 'load', path }, basename(path)),
    newWorkbook: () => start({ op: 'new' }, 'the new workbook'),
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
  return {
    loadWorkbook: async (path: string) => wrap(await core.loadWorkbook(path)),
    ...(core.newWorkbook ? { newWorkbook: async () => wrap(await core.newWorkbook!()) } : {}),
  };
}
