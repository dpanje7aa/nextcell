// Stand-in for core/worker.ts in the progressive-open unit tests: speaks the same protocol over
// Node IPC. Behaviour comes from the file name, e.g. "full-600_preview-50_oom.xlsx":
//   full-<ms>     the full load takes this long (four progress steps)
//   preview-<ms>  the preview takes this long
//   parity-<ms>   the parity report takes this long
//   nopreview     the core has no preview (answers null)
//   oom           the full load allocates until V8 runs out of heap (spawn with a small --max-old-space-size)
//   crash         the full load aborts with a Rust-style panic
//   huge          the size estimate is far beyond the heap
import { getHeapStatistics } from 'node:v8';
import { basename } from 'node:path';

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const opt = (path, key, dflt) => {
  const m = new RegExp(`${key}-(\\d+)`).exec(basename(path));
  return m ? Number(m[1]) : dflt;
};
const has = (path, flag) => basename(path).split(/[_.]/).includes(flag);
const heapLimitMB = () => Math.round(getHeapStatistics().heap_size_limit / 1048576);
const NOT_YET = 'The workbook is still loading: it shows the values saved in the file and cannot be edited or recalculated yet.';

let book = null; // { path, preview, id }
let seq = 0;

const sheet = { name: 'S', index: 0, usedRange: 'A1:B2', rowCount: 2, columnCount: 2, formulaCount: 1 };
const cell = (ref) => ({ ref, type: 'number', value: book?.preview ? 1 : 2, formatted: book?.preview ? '1' : '2' });

async function handle(msg) {
  if (msg.op === 'estimate') {
    const huge = has(msg.path, 'huge');
    return { fileBytes: 10, uncompressedBytes: 100, sheetXmlBytes: 100, sheetParts: 1, estimatedCells: huge ? 48_000_000 : 1000, estimatedHeapMB: huge ? 40_000 : 200, estimatedPreviewHeapMB: 160, heapLimitMB: heapLimitMB() };
  }
  if (msg.op === 'preview') {
    if (has(msg.path, 'nopreview')) return null;
    await sleep(opt(msg.path, 'preview', 50));
    book = { path: msg.path, preview: true, id: `preview-${++seq}` };
    return { id: book.id, path: msg.path, coreKind: 'real', sheets: [sheet], definedNames: [], supports: { cellState: false, styles: false, ops: false }, preview: true, heapLimitMB: heapLimitMB() };
  }
  if (msg.op === 'load') {
    const total = opt(msg.path, 'full', 100);
    const phases = ['unzip', 'read', 'engine', 'calculate'];
    for (let i = 0; i < 4; i++) {
      if (msg.progress) process.send({ id: msg.id, progress: { phase: phases[i], step: i + 1, steps: 4 } });
      await sleep(total / 4);
      if (i === 2 && has(msg.path, 'crash')) {
        process.stderr.write("thread '<unnamed>' panicked at base/src/model.rs:12:3:\nattempt to divide by zero\n");
        process.abort();
      }
      if (i === 3 && has(msg.path, 'oom')) {
        const keep = [];
        for (;;) keep.push(new Array(1e5).fill(Math.random()));
      }
    }
    book = { path: msg.path, preview: false, id: `full-${++seq}` };
    return { id: book.id, path: msg.path, coreKind: 'real', sheets: [sheet], definedNames: [], supports: { cellState: false, styles: false, ops: false }, preview: false, heapLimitMB: heapLimitMB() };
  }
  if (msg.op === 'new') {
    book = { path: '', preview: false, id: `new-${++seq}` };
    return { id: book.id, path: '', coreKind: 'real', sheets: [sheet], definedNames: [], supports: { cellState: false, styles: false, ops: false }, isNew: true };
  }
  if (msg.op !== 'call') throw new Error(`unsupported op ${msg.op}`);
  const [a0, a1] = msg.args;
  switch (msg.method) {
    case 'getCell':
      return cell(a1);
    case 'getCells':
      return [[cell('A1'), cell('B1')]];
    case 'setCell':
      if (book.preview) throw new Error(NOT_YET);
      return { changed: [{ sheet: a0, ref: a1 }] };
    case 'parityReport':
      if (book.preview) throw new Error(NOT_YET);
      await sleep(book.path ? opt(book.path, 'parity', 20) : 0);
      return { basis: book.path ? 'file' : 'new', totalFormulaCells: 1, counts: { match: 1, mismatch: 0, 'no-cache': 0, volatile: 0, 'unsupported-fn': 0, 'external-link': 0 }, issues: [], unsupportedFunctions: [] };
    case 'vbaInventory':
      if (book.preview) throw new Error(NOT_YET);
      return [];
    default:
      return null;
  }
}

let chain = Promise.resolve();
process.on('message', (msg) => {
  chain = chain.then(async () => {
    try {
      process.send({ id: msg.id, ok: true, result: (await handle(msg)) ?? null });
    } catch (err) {
      process.send({ id: msg.id, ok: false, error: err.message });
    }
  });
});
