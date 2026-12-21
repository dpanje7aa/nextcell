/** Spawns core/worker.ts (built to out/main/coreWorker.js) as an Electron utility process. */
import { utilityProcess } from 'electron';
import { join } from 'node:path';
import type { ChildHandle } from './remote';
import type { ToWorker } from './protocol';

export function spawnUtilityEngine(): ChildHandle {
  const child = utilityProcess.fork(join(__dirname, 'coreWorker.js'), [], {
    serviceName: 'NextCell calc engine',
    stdio: ['ignore', 'pipe', 'pipe'],
    env: { ...process.env },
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
