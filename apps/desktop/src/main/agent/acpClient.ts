/**
 * Minimal ACP (Agent Client Protocol, v1) client over newline-delimited
 * JSON-RPC 2.0 on a child's stdio. Types come from @agentclientprotocol/sdk
 * 2.15.0 (protocol version 1); the transport is our own so that unknown or
 * malformed messages from an agent are tolerated, never fatal.
 *
 * The client advertises NO filesystem and NO terminal capabilities: any
 * fs/* or terminal/* request is answered with "method not found".
 */
import type { Readable, Writable } from 'node:stream';

export const ACP_PROTOCOL_VERSION = 1;

export class AcpError extends Error {
  constructor(
    public code: number,
    message: string,
    public data?: unknown,
  ) {
    super(message);
  }
  /** -32000 is ACP's "authentication required". */
  get authRequired(): boolean {
    return this.code === -32000 || /auth(entication)? required|not (logged|signed) in|please (log|sign) ?in/i.test(this.message);
  }
}

type Json = Record<string, unknown>;

export interface AcpClientOptions {
  onNotification(method: string, params: unknown): void;
  onRequest(method: string, params: unknown): Promise<unknown> | unknown;
  /** Lines that are not JSON-RPC (agents sometimes log to stdout). */
  onNoise?(line: string): void;
  /** Raw protocol log (diagnostics). */
  onTraffic?(dir: 'in' | 'out', line: string): void;
}

export class AcpClient {
  private nextId = 1;
  private pending = new Map<number | string, { resolve: (v: unknown) => void; reject: (e: Error) => void; method: string }>();
  private buf = '';
  private closed = false;

  constructor(
    private input: Readable,
    private output: Writable,
    private opts: AcpClientOptions,
  ) {
    input.setEncoding('utf8');
    input.on('data', (chunk: string) => this.onData(chunk));
    input.on('end', () => this.close(new Error('The agent closed its connection.')));
    output.on('error', () => this.close(new Error('The agent stopped reading its input.')));
  }

  private onData(chunk: string): void {
    this.buf += chunk;
    if (this.buf.length > 64 * 1024 * 1024) {
      this.buf = '';
      return;
    }
    let i: number;
    while ((i = this.buf.indexOf('\n')) >= 0) {
      const line = this.buf.slice(0, i).trim();
      this.buf = this.buf.slice(i + 1);
      if (line) this.onLine(line);
    }
  }

  private onLine(line: string): void {
    this.opts.onTraffic?.('in', line);
    let msg: Json;
    try {
      const v = JSON.parse(line) as unknown;
      if (!v || typeof v !== 'object' || Array.isArray(v)) throw new Error('not an object');
      msg = v as Json;
    } catch {
      this.opts.onNoise?.(line);
      return;
    }
    const id = msg.id as number | string | undefined | null;
    if (typeof msg.method === 'string') {
      if (id === undefined || id === null) {
        try {
          this.opts.onNotification(msg.method, msg.params);
        } catch {
          /* a bad notification never breaks the connection */
        }
        return;
      }
      void this.answer(id, msg.method, msg.params);
      return;
    }
    if (id === undefined || id === null) return;
    const p = this.pending.get(id);
    if (!p) return;
    this.pending.delete(id);
    if (msg.error && typeof msg.error === 'object') {
      const e = msg.error as Json;
      p.reject(new AcpError(typeof e.code === 'number' ? e.code : -32603, typeof e.message === 'string' ? e.message : 'Agent error', e.data));
    } else p.resolve(msg.result);
  }

  private async answer(id: number | string, method: string, params: unknown): Promise<void> {
    try {
      const result = await this.opts.onRequest(method, params);
      this.send({ jsonrpc: '2.0', id, result: result ?? null });
    } catch (err) {
      const e = err instanceof AcpError ? err : new AcpError(-32603, (err as Error).message);
      this.send({ jsonrpc: '2.0', id, error: { code: e.code, message: e.message } });
    }
  }

  private send(msg: Json): void {
    if (this.closed) return;
    const line = JSON.stringify(msg);
    this.opts.onTraffic?.('out', line);
    try {
      this.output.write(`${line}\n`);
    } catch {
      /* closed underneath us */
    }
  }

  request<T = unknown>(method: string, params: unknown, timeoutMs = 0): Promise<T> {
    if (this.closed) return Promise.reject(new AcpError(-32603, 'The agent is not running.'));
    const id = this.nextId++;
    return new Promise<T>((resolve, reject) => {
      let timer: NodeJS.Timeout | undefined;
      const done = <V>(f: (v: V) => void) => (v: V) => {
        if (timer) clearTimeout(timer);
        f(v);
      };
      this.pending.set(id, { resolve: done(resolve as (v: unknown) => void), reject: done(reject), method });
      if (timeoutMs > 0)
        timer = setTimeout(() => {
          if (!this.pending.has(id)) return;
          this.pending.delete(id);
          reject(new AcpError(-32603, `The agent did not answer ${method} within ${Math.round(timeoutMs / 1000)}s.`));
        }, timeoutMs);
      this.send({ jsonrpc: '2.0', id, method, params });
    });
  }

  notify(method: string, params: unknown): void {
    this.send({ jsonrpc: '2.0', method, params });
  }

  close(reason = new Error('Connection closed.')): void {
    if (this.closed) return;
    this.closed = true;
    for (const p of this.pending.values()) p.reject(new AcpError(-32603, reason.message));
    this.pending.clear();
  }

  get isClosed(): boolean {
    return this.closed;
  }
}

/** Method-not-found error for capabilities the client does not offer. */
export function methodNotFound(method: string): AcpError {
  return new AcpError(-32601, `NextCell does not offer ${method}: this app gives agents no file or terminal access.`);
}
