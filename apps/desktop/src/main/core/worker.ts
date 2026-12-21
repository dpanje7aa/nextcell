/**
 * Calc-engine child process (Electron utilityProcess, or a plain Node child
 * for tests). Holds one workbook (handle 0) and the clones made from it (the
 * agent's draft). IronCalc can abort the process on malformed files (a Rust
 * panic that cannot be caught); because it runs here, the main process only
 * sees this child exit and reports it.
 */
import { getHeapStatistics } from 'node:v8';
import type { CalcCore, Workbook, WorkbookOp, WorkbookSnapshot } from '@contract';
import { selectCore } from './select';
import { REMOTE_METHODS, type EngineEstimate, type FromWorker, type LoadResult, type ToWorker } from './protocol';

interface Port {
  on(cb: (msg: ToWorker) => void): void;
  post(msg: FromWorker): void;
}

function port(): Port {
  const pp = (process as unknown as { parentPort?: { on(e: 'message', cb: (e: { data: ToWorker }) => void): void; postMessage(m: unknown): void } }).parentPort;
  if (pp) return { on: (cb) => pp.on('message', (e) => cb(e.data)), post: (m) => pp.postMessage(m) };
  if (process.send) return { on: (cb) => process.on('message', (m) => cb(m as ToWorker)), post: (m) => process.send!(m) };
  throw new Error('calc worker must run as a child process');
}

const io = port();
const books = new Map<number, Workbook>();
let nextHandle = 1;
/**
 * Undo snapshots (engine bytes + host state) stay here: they can be megabytes and the main
 * process only needs to name them. The main process frees them when history drops a step.
 */
const snaps = new Map<number, WorkbookSnapshot>();
let nextSnap = 1;

const supportsOf = (wb: Workbook) => ({
  cellState: !!(wb.getCellState && wb.restoreCellState),
  styles: !!(wb.workbookStyles && wb.sheetLayout && wb.getStyles),
  ops: !!(wb.applyOps && wb.restoreSnapshot && wb.clone),
});

/** Methods after which sheets and names are sent back (edits can add sheets or grow used ranges). */
const MUTATING = new Set(['setCell', 'restoreCellState', 'recalc', 'applyOps', 'restoreSnapshot']);

const heapLimitMB = () => Math.round(getHeapStatistics().heap_size_limit / 1048576);

async function handle(msg: ToWorker): Promise<FromWorker> {
  if (msg.op === 'estimate') {
    const { core } = await selectCore();
    const est: EngineEstimate | null = core.estimateLoad ? { ...core.estimateLoad(msg.path), heapLimitMB: heapLimitMB() } : null;
    return { id: msg.id, ok: true, result: est };
  }
  if (msg.op === 'load' || msg.op === 'new' || msg.op === 'preview') {
    if (books.has(0)) throw new Error('This engine process already holds a workbook');
    const selected = await selectCore();
    const core: CalcCore = selected.core;
    let wb: Workbook;
    if (msg.op === 'new') {
      if (!core.newWorkbook) throw new Error('This calculation engine cannot create new workbooks');
      wb = await core.newWorkbook();
    } else if (msg.op === 'preview') {
      if (!core.previewWorkbook) return { id: msg.id, ok: true, result: null };
      wb = await core.previewWorkbook(msg.path);
    } else {
      const id = msg.id;
      // calc-core yields to the event loop after each report, so these go out while it works.
      wb = await core.loadWorkbook(msg.path, msg.progress ? { onProgress: (progress) => io.post({ id, progress }) } : undefined);
    }
    books.set(0, wb);
    const result: LoadResult = {
      id: wb.id, path: wb.path, coreKind: selected.kind, coreNote: selected.note, sheets: wb.getSheets(), definedNames: wb.definedNames(), supports: supportsOf(wb),
      isNew: wb.isNew === true, preview: wb.preview === true, heapLimitMB: heapLimitMB(),
    };
    return { id: msg.id, ok: true, result };
  }
  if (msg.op === 'drop-snapshots') {
    for (const i of msg.ids) snaps.delete(i);
    return { id: msg.id, ok: true, result: null };
  }
  const target = msg.target ?? 0;
  const wb = books.get(target);
  if (!wb) throw new Error(target === 0 ? 'No workbook loaded' : 'That draft no longer exists');
  if (msg.op === 'clone') {
    if (!wb.clone) throw new Error('This calculation engine cannot copy a workbook');
    const c = wb.clone();
    const h = nextHandle++;
    books.set(h, c);
    return { id: msg.id, ok: true, result: { handle: h, id: c.id }, sheets: c.getSheets(), definedNames: c.definedNames() };
  }
  if (msg.op === 'dispose') {
    if (target === 0) throw new Error('Close the workbook instead');
    books.delete(target);
    wb.close();
    return { id: msg.id, ok: true, result: null };
  }
  if (!(REMOTE_METHODS as readonly string[]).includes(msg.method)) throw new Error(`Unknown method ${msg.method}`);
  let result: unknown;
  if (msg.method === 'applyOps') {
    if (!wb.applyOps) throw new Error('This calculation engine cannot edit workbook structure');
    const res = wb.applyOps(msg.args[0] as WorkbookOp[], { returnUndo: true });
    const { undo, ...rest } = res;
    let undoId: number | undefined;
    if (undo) snaps.set((undoId = nextSnap++), undo);
    result = { ...rest, undoId };
  } else if (msg.method === 'restoreSnapshot') {
    const snap = snaps.get(msg.args[0] as number);
    if (!snap || !wb.restoreSnapshot) throw new Error('That undo step is no longer available');
    const { undo, ...rest } = wb.restoreSnapshot(snap, { returnUndo: true });
    let undoId: number | undefined;
    if (undo) snaps.set((undoId = nextSnap++), undo);
    result = { ...rest, undoId };
  } else {
    const fn = (wb as unknown as Record<string, ((...a: unknown[]) => unknown) | undefined>)[msg.method];
    // Optional contract members a core may lack answer null.
    result = fn ? fn.apply(wb, msg.args) : null;
  }
  const mutating = MUTATING.has(msg.method);
  return { id: msg.id, ok: true, result: result ?? null, sheets: mutating ? wb.getSheets() : undefined, definedNames: mutating ? wb.definedNames() : undefined };
}

// Requests are handled strictly in order: the engine is single-threaded and
// stateful, so an edit must finish before the next read sees it.
let chain: Promise<void> = Promise.resolve();
io.on((msg) => {
  chain = chain.then(async () => {
    try {
      io.post(await handle(msg));
    } catch (err) {
      io.post({ id: msg.id, ok: false, error: (err as Error)?.message ?? String(err) });
    }
  });
});
