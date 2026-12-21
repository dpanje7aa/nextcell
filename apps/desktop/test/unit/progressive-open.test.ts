/**
 * Opening large workbooks: progress, the read-only preview shown first and swapped for the full
 * workbook, cancelling a load, workbooks too large for the engine's heap, and the parity cache on
 * disk. Engine processes are plain Node children running test/fixtures/fake-load-worker.mjs.
 */
import { describe, expect, it } from 'vitest';
import { fork } from 'node:child_process';
import { copyFileSync, mkdtempSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createCalcCore } from '@app/calc-core';
import type { LoadProgress } from '@contract';
import type { LoadStatus, WorkbookSummary } from '@shared/ipc';
import { createLocalCore, createRemoteCore, OpenCancelledError, type ChildHandle, type EngineRole } from '../../src/main/core/remote';
import { AppSession } from '../../src/main/session';
import { ParityCache } from '../../src/main/parityCache';

const WORKER = join(import.meta.dirname, '../fixtures/fake-load-worker.mjs');
const PORTFOLIO = join(import.meta.dirname, '../fixtures/Portfolio.xlsx');
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

interface Spawned {
  role: EngineRole | undefined;
  pid: number | undefined;
  exited: boolean;
}

/** Spawns fake engines and records each one, so tests can check none is left running. */
function spawner(opts: { heapMB?: number } = {}) {
  const children: Spawned[] = [];
  const spawn = (role?: EngineRole): ChildHandle => {
    // The full load runs with a small heap so "oom" files really run out of memory.
    const execArgv = role === 'load' && opts.heapMB ? [`--max-old-space-size=${opts.heapMB}`] : [];
    const child = fork(WORKER, [], { stdio: ['ignore', 'ignore', 'pipe', 'ipc'], execArgv });
    const rec: Spawned = { role, pid: child.pid, exited: false };
    children.push(rec);
    child.once('exit', () => (rec.exited = true));
    return {
      pid: child.pid,
      send: (m) => child.send(m),
      onMessage: (cb) => child.on('message', cb as never),
      onExit: (cb) => child.once('exit', (code, signal) => cb(code ?? (signal === 'SIGABRT' ? 134 : null))),
      onStderr: (cb) => child.stderr!.on('data', (d) => cb(String(d))),
      kill: () => void child.kill(),
    };
  };
  return { spawn, children };
}

function setup(opts: { heapMB?: number; loadTimeoutMs?: number } = {}) {
  const dir = mkdtempSync(join(tmpdir(), 'progressive-'));
  const sp = spawner(opts);
  const session = new AppSession(createRemoteCore(sp.spawn, { loadTimeoutMs: opts.loadTimeoutMs }), join(dir, 'data'));
  const events: (WorkbookSummary | null)[] = [];
  const progress: (LoadStatus | null)[] = [];
  session.on('workbook', (w) => events.push(w));
  session.on('load-progress', (p) => progress.push(p));
  /** A file whose name tells the fake engine how to behave. */
  const file = (name: string) => {
    const p = join(dir, name);
    writeFileSync(p, `contents of ${name}`);
    return p;
  };
  return { dir, session, events, progress, file, children: sp.children };
}

async function until(cond: () => boolean, ms = 5000): Promise<void> {
  const end = Date.now() + ms;
  while (!cond()) {
    if (Date.now() > end) throw new Error('timed out waiting');
    await sleep(10);
  }
}

describe('load progress', () => {
  it('arrives in order, before the reply, and keeps the watchdog from firing', async () => {
    const sp = spawner();
    // 4 steps of 150ms each: longer than the 300ms timeout in all, shorter per step.
    const core = createRemoteCore(sp.spawn, { loadTimeoutMs: 300 });
    const seen: LoadProgress[] = [];
    const wb = await core.loadWorkbook(join(tmpdir(), 'full-600.xlsx'), { onProgress: (p) => seen.push(p) });
    expect(seen.map((p) => `${p.step}/${p.steps} ${p.phase}`)).toEqual(['1/4 unzip', '2/4 read', '3/4 engine', '4/4 calculate']);
    expect(wb.preview).toBe(false);
    wb.close();
  });

  it('a session reports five steps, the last one verification, then clears', async () => {
    const t = setup();
    await t.session.open(t.file('full-200_preview-20.xlsx'));
    const steps = t.progress.filter((p): p is LoadStatus => !!p);
    expect(steps.map((p) => p.step)).toEqual([1, 1, 2, 3, 4, 5]);
    expect(steps.at(-1)).toMatchObject({ phase: 'verify', steps: 5, label: "verifying against Excel's saved values" });
    expect(t.progress.at(-1)).toBeNull();
    expect(t.session.loadStatus).toBeNull();
  });
});

describe('progressive open', () => {
  it('shows the read-only preview first, then swaps in the verified workbook and closes the preview', async () => {
    const t = setup();
    const done = t.session.open(t.file('full-600_preview-30.xlsx'));
    await until(() => t.events.length > 0);
    const first = t.events[0]!;
    expect(first.readOnly).toMatchObject({ kind: 'loading' });
    expect(first.id).toMatch(/^preview-/);
    expect(first.canBuild).toBe(false);
    // Reads work and show the saved values; edits and parity say why not.
    expect((await t.session.requireWorkbook().getCell('S', 'A1')).value).toBe(1);
    await expect(t.session.setCell('S', 'A1', '5')).rejects.toThrow(/still loading/);
    expect(() => t.session.parityReport()).toThrow(/Still verifying/);
    const final = await done;
    expect(final.readOnly).toBeNull();
    expect(final.id).toMatch(/^full-/);
    expect(final.parity.total).toBe(1);
    expect(t.events.at(-1)).toBe(final);
    expect((await t.session.requireWorkbook().getCell('S', 'A1')).value).toBe(2);
    const preview = t.children.find((c) => c.role === 'preview')!;
    await until(() => preview.exited);
    expect(t.children.filter((c) => !c.exited).map((c) => c.role)).toEqual(['load']);
    // Same file, same workbook: the view and its formatting are re-read, nothing else.
    expect(final.formatRevision).toBeGreaterThan(first.formatRevision ?? 0);
    expect(t.session.parityReport().totalFormulaCells).toBe(1);
    t.session.close();
  });

  it('skips the preview when the full workbook is ready first', async () => {
    const t = setup();
    const final = await t.session.open(t.file('full-40_preview-1500.xlsx'));
    expect(final.id).toMatch(/^full-/);
    // Shown (read-only, verifying) and then ready: the preview never appeared.
    expect(t.events.every((e) => e && e.id === final.id)).toBe(true);
    expect(t.events[0]!.readOnly?.kind).toBe('loading');
    const preview = t.children.find((c) => c.role === 'preview')!;
    await until(() => preview.exited);
    t.session.close();
  });

  it('a second open cancels the first: both its processes end and it never swaps in', async () => {
    const t = setup();
    const a = t.file('full-1500_preview-30.xlsx');
    const first = t.session.open(a);
    await until(() => t.events.length > 0);
    const second = t.session.open(t.file('full-100_preview-20.xlsx'));
    await expect(first).rejects.toBeInstanceOf(OpenCancelledError);
    const s = await second;
    expect(s.path).not.toBe(a);
    const firstProcs = t.children.slice(0, 2);
    await until(() => firstProcs.every((c) => c.exited));
    // Long after the first file would have loaded: nothing about it arrives.
    const n = t.events.length;
    await sleep(1700);
    expect(t.events.length).toBe(n);
    expect(t.session.summary!.path).toBe(s.path);
    t.session.close();
  });

  it('a new workbook or closing cancels a load in progress', async () => {
    const t = setup();
    const first = t.session.open(t.file('full-1500_preview-30.xlsx')).catch((e: unknown) => e);
    await until(() => t.events.length > 0);
    const created = await t.session.newWorkbook();
    expect(await first).toBeInstanceOf(OpenCancelledError);
    expect(created.isNew).toBe(true);
    expect(t.session.summary!.readOnly).toBeNull();
    const second = t.session.open(t.file('full-1500_preview-30.xlsx'));
    await sleep(100);
    t.session.close();
    await expect(second).rejects.toBeInstanceOf(OpenCancelledError);
    await until(() => t.children.every((c) => c.exited));
  });

  it('a crash while loading puts back the workbook that was open, engine and all', async () => {
    const t = setup();
    const good = await t.session.open(t.file('full-50_preview-20.xlsx'));
    const pid = t.session.workbook!.pid;
    const err = await t.session.open(t.file('full-400_preview-20_crash.xlsx')).catch((e: Error) => e);
    expect(err).toBeInstanceOf(Error);
    expect((err as Error).message).toMatch(/crashed while reading it.*attempt to divide by zero/);
    // The preview was on screen meanwhile; now the earlier workbook is back.
    expect(t.events.some((e) => e?.readOnly?.kind === 'loading' && e.path.includes('crash'))).toBe(true);
    expect(t.events.at(-1)?.id).toBe(good.id);
    expect(t.session.workbook!.pid).toBe(pid);
    expect(t.session.summary!.readOnly).toBeNull();
    await t.session.setCell('S', 'A1', '3');
    t.session.close();
  });

  it('a crash while loading with nothing open before leaves nothing open', async () => {
    const t = setup();
    await expect(t.session.open(t.file('full-300_preview-20_crash.xlsx'))).rejects.toThrow(/crashed while reading it/);
    expect(t.session.workbook).toBeNull();
    expect(t.events.at(-1)).toBeNull();
  });
});

describe('workbooks too large for the engine', () => {
  it('running out of memory during the full load keeps the preview, read-only for good', async () => {
    const t = setup({ heapMB: 48 });
    const s = await t.session.open(t.file('full-200_preview-20_oom.xlsx'));
    expect(s.readOnly?.kind).toBe('too-large');
    expect(s.readOnly?.reason).toMatch(/^This workbook is too large to recalculate in NextCell \(about 1,000 cells\)\. You are seeing the values Excel saved; editing and the assistant are unavailable\.$/);
    expect(s.canBuild).toBe(false);
    expect(t.session.workbook!.preview).toBe(true);
    expect((await t.session.requireWorkbook().getCell('S', 'A1')).value).toBe(1);
    await expect(t.session.setCell('S', 'A1', '3')).rejects.toThrow(/too large/);
    expect(() => t.session.parityReport()).toThrow(/too large/);
    expect(t.children.find((c) => c.role === 'load')!.exited).toBe(true);
    expect(t.session.loadStatus).toBeNull();
    // A later failed open keeps it (like any open workbook).
    await expect(t.session.open(t.file('full-50_preview-20_crash.xlsx'))).rejects.toThrow(/crashed/);
    expect(t.session.summary!.readOnly?.kind).toBe('too-large');
    t.session.close();
  });

  it('a workbook estimated far beyond the heap skips the full load', async () => {
    const t = setup();
    const started = Date.now();
    const s = await t.session.open(t.file('full-5000_preview-30_huge.xlsx'));
    expect(Date.now() - started).toBeLessThan(2500);
    expect(s.readOnly?.kind).toBe('too-large');
    expect(s.readOnly?.reason).toContain('about 48 million cells');
    const full = t.children.find((c) => c.role === 'load')!;
    await until(() => full.exited);
    t.session.close();
  });

  it('.xlsb and .xls get a specific message', async () => {
    const t = setup();
    await expect(t.session.open(t.file('Model.xlsb'))).rejects.toThrow('NextCell cannot open Model.xlsb: .xlsb workbooks are not supported. Open it in Excel and save it as .xlsx or .xlsm first.');
    await expect(t.session.open(t.file('Old.xls'))).rejects.toThrow(/save it as \.xlsx or \.xlsm first/);
    expect(t.children).toHaveLength(0);
  });
});

describe('parity cache on disk', () => {
  function realSession(dataDir: string, version: string) {
    return new AppSession(createLocalCore(createCalcCore(), 'real'), dataDir, undefined, { cacheVersion: version });
  }
  function fixture() {
    const dir = mkdtempSync(join(tmpdir(), 'paritycache-'));
    const file = join(dir, 'Portfolio.xlsx');
    copyFileSync(PORTFOLIO, file);
    return { dir, file, data: join(dir, 'data') };
  }

  it('survives a new session (app restart) and is invalidated by a version change', async () => {
    const f = fixture();
    const a = realSession(f.data, 'app 1 / ironcalc 0.9.1');
    const first = await a.open(f.file);
    expect(a.parityRuns).toBe(1);
    a.close();
    const b = realSession(f.data, 'app 1 / ironcalc 0.9.1');
    const again = await b.open(f.file);
    expect(b.parityRuns).toBe(0);
    expect(again.parity).toEqual(first.parity);
    expect(b.parityReport().totalFormulaCells).toBe(first.parity.total);
    b.close();
    const c = realSession(f.data, 'app 1 / ironcalc 0.9.2');
    await c.open(f.file);
    expect(c.parityRuns).toBe(1);
    c.close();
  });

  it('a corrupt cache file is a miss, never an error', async () => {
    const f = fixture();
    const a = realSession(f.data, 'v1');
    await a.open(f.file);
    a.close();
    const cacheDir = join(f.data, 'parity-cache');
    const files = readdirSync(cacheDir);
    expect(files).toHaveLength(1);
    writeFileSync(join(cacheDir, files[0]), '{"version": "v1", "key": tru');
    const b = realSession(f.data, 'v1');
    const s = await b.open(f.file);
    expect(b.parityRuns).toBe(1);
    expect(s.parity.total).toBeGreaterThan(40);
    // Rewritten whole.
    expect(JSON.parse(readFileSync(join(cacheDir, files[0]), 'utf8')).version).toBe('v1');
    b.close();
  });

  it('keeps the newest entries and skips reports that are too big', () => {
    const dir = mkdtempSync(join(tmpdir(), 'paritycache-'));
    const report = (n: number) => ({ basis: 'file', totalFormulaCells: n, counts: {}, issues: [], unsupportedFunctions: [] }) as never;
    const cache = new ParityCache(dir, 'v', { maxEntries: 3, maxEntryBytes: 2000 });
    for (let i = 0; i < 5; i++) cache.set(`k${i}`, report(i));
    expect(readdirSync(join(dir, 'parity-cache')).filter((n) => n.endsWith('.json'))).toHaveLength(3);
    cache.set('big', { ...(report(9) as object), issues: Array.from({ length: 100 }, (_, i) => ({ sheet: 'S', ref: `A${i}`, status: 'mismatch', formula: '=1', cached: 1, computed: 2 })) } as never);
    const fresh = new ParityCache(dir, 'v');
    expect(fresh.get('big')).toBeUndefined();
    expect(fresh.get('k4')?.totalFormulaCells).toBe(4);
    expect(fresh.get('k0')).toBeUndefined();
    expect(new ParityCache(dir, 'other').get('k4')).toBeUndefined();
  });
});
