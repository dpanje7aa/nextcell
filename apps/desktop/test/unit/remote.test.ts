import { describe, expect, it } from 'vitest';
import { fork } from 'node:child_process';
import { join } from 'node:path';
import { createRemoteCore, EngineCrashError, panicMessage, type ChildHandle } from '../../src/main/core/remote';

const WORKER = join(import.meta.dirname, '../fixtures/fake-engine-worker.mjs');

function spawnNode(): ChildHandle {
  const child = fork(WORKER, [], { stdio: ['ignore', 'ignore', 'pipe', 'ipc'] });
  return {
    pid: child.pid,
    send: (m) => child.send(m),
    onMessage: (cb) => child.on('message', cb as never),
    onExit: (cb) => child.once('exit', (code, signal) => cb(code ?? (signal === 'SIGABRT' ? 134 : null))),
    onStderr: (cb) => child.stderr!.on('data', (d) => cb(String(d))),
    kill: () => void child.kill(),
  };
}

describe('remote calc core (child process)', () => {
  it('a native abort while loading rejects with a readable error', async () => {
    const core = createRemoteCore(spawnNode);
    const err = await core.loadWorkbook('/x/abort.xlsx').catch((e) => e);
    expect(err).toBeInstanceOf(EngineCrashError);
    expect(err.message).toMatch(/^Could not open abort\.xlsx: the calculation engine crashed while reading it \(aborted, exit code 134: index out of bounds/);
    expect(err.engineMessage).toContain('styles.rs:309');
  });

  it('a crash after load rejects pending calls and fires onLost once', async () => {
    const wb = await createRemoteCore(spawnNode).loadWorkbook('/x/ok.xlsx');
    expect(wb.getSheets()[0].name).toBe('S');
    // depth defaults to 1 across the boundary (the core's own default is unlimited)
    expect(await wb.precedents('S', 'A1')).toEqual(['S', 'A1', 1]);
    await expect(wb.getCell('Nope', 'A1')).rejects.toThrow('Unknown sheet');
    const lost: string[] = [];
    wb.onLost((e) => lost.push(e.message));
    await expect(wb.recalc()).rejects.toThrow(/stopped while working on ok\.xlsx/);
    expect(lost).toHaveLength(1);
    await expect(wb.getCell('S', 'A1')).rejects.toThrow(/no longer running/);
  });

  it('a hung engine is killed after the timeout', async () => {
    const core = createRemoteCore(spawnNode, { loadTimeoutMs: 300 });
    await expect(core.loadWorkbook('/x/hang.xlsx')).rejects.toThrow(/no answer to open within 0s/);
  });

  it('extracts the panic line', () => {
    expect(panicMessage("thread 'x' panicked at a.rs:1:2:\nboom\nnote: ...")).toBe('boom (a.rs:1:2)');
    expect(panicMessage('fatal runtime error: stack overflow')).toBe('stack overflow');
  });
});

describe('remote watchdog', () => {
  it('times only the request in progress, not time spent queued behind it', async () => {
    const wb = await createRemoteCore(spawnNode, { callTimeoutMs: 400, heavyTimeoutMs: 5000 }).loadWorkbook('/x/ok.xlsx');
    // "slow" heavy call takes 700ms in the fake engine; the quick call queued behind it must survive.
    const slow = wb.vbaInventory();
    const quick = wb.precedents('S', 'A1');
    await expect(slow).resolves.toEqual('slow-done');
    await expect(quick).resolves.toEqual(['S', 'A1', 1]);
    wb.close();
  });
});
