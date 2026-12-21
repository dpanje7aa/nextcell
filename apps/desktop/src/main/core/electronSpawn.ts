/** Spawns core/worker.ts (built to out/main/coreWorker.js) as an Electron utility process. */
import { utilityProcess } from 'electron';
import { join } from 'node:path';
import type { ChildHandle, EngineRole } from './remote';
import type { ToWorker } from './protocol';

/**
 * V8 heap for an engine process, in MB. Electron 45 ignores a bare --max-old-space-size in a
 * utility process's execArgv; only --js-flags reaches V8. Measured: the default is already the
 * ceiling (heap_size_limit 4192 MB: the pointer-compression cage), larger values are clamped to
 * it, smaller ones are honoured. It is set explicitly so the ceiling does not silently shrink
 * if a later Electron lowers the default. NEXTCELL_LOAD_HEAP_MB lowers it for the full load
 * only, so tests can make a real load run out of memory.
 */
function heapMB(role: EngineRole): number {
  const test = Number(process.env.NEXTCELL_LOAD_HEAP_MB);
  return role === 'load' && Number.isFinite(test) && test > 0 ? test : 4096;
}

export function spawnUtilityEngine(role: EngineRole = 'load'): ChildHandle {
  const child = utilityProcess.fork(join(__dirname, 'coreWorker.js'), [], {
    serviceName: role === 'preview' ? 'NextCell workbook preview' : 'NextCell calc engine',
    stdio: ['ignore', 'pipe', 'pipe'],
    env: { ...process.env },
    execArgv: [`--js-flags=--max-old-space-size=${heapMB(role)}`],
  });
  // Messages sent before the process has spawned are queued here.
  let ready = false;
  const queue: ToWorker[] = [];
  child.once('spawn', () => {
    ready = true;
    queue.splice(0).forEach((m) => child.postMessage(m));
  });
  child.stdout?.on('data', (d: Buffer) => process.stdout.write(`[engine] ${d}`));
  return {
    get pid() {
      return child.pid;
    },
    send: (msg) => (ready ? child.postMessage(msg) : queue.push(msg)),
    onMessage: (cb) => child.on('message', cb),
    onExit: (cb) => child.once('exit', (code) => cb(code)),
    onStderr: (cb) =>
      child.stderr?.on('data', (d: Buffer) => {
        process.stderr.write(`[engine] ${d}`);
        cb(d.toString());
      }),
    kill: () => {
      child.kill();
    },
  };
}
