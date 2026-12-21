/**
 * Streamable HTTP MCP endpoint on 127.0.0.1 (random port), stateless mode,
 * guarded by a per-launch bearer token. A fresh McpServer is created per
 * request so no session state lives in the transport.
 */
import { createServer, type IncomingMessage, type Server, type ServerResponse } from 'node:http';
import { randomBytes, timingSafeEqual } from 'node:crypto';
import { StreamableHTTPServerTransport } from '@modelcontextprotocol/sdk/server/streamableHttp.js';
import type { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';

export interface McpHttpHandle {
  url: string;
  token: string;
  port: number;
  /** Number of authorised requests served (diagnostics/tests). */
  requests(): number;
  close(): Promise<void>;
}

function readBody(req: IncomingMessage): Promise<unknown> {
  return new Promise((resolve, reject) => {
    const chunks: Buffer[] = [];
    let size = 0;
    req.on('data', (c: Buffer) => {
      size += c.length;
      if (size > 4 * 1024 * 1024) {
        reject(new Error('body too large'));
        req.destroy();
        return;
      }
      chunks.push(c);
    });
    req.on('end', () => {
      if (!chunks.length) return resolve(undefined);
      try {
        resolve(JSON.parse(Buffer.concat(chunks).toString('utf8')));
      } catch (e) {
        reject(e);
      }
    });
    req.on('error', reject);
  });
}

function authorised(req: IncomingMessage, token: string): boolean {
  const h = req.headers.authorization ?? '';
  const m = /^Bearer\s+(.+)$/i.exec(h);
  if (!m) return false;
  const a = Buffer.from(m[1]);
  const b = Buffer.from(token);
  return a.length === b.length && timingSafeEqual(a, b);
}

export async function startMcpHttp(factory: () => McpServer, opts: { token?: string } = {}): Promise<McpHttpHandle> {
  const token = opts.token ?? randomBytes(24).toString('base64url');
  let served = 0;
  const server: Server = createServer(async (req: IncomingMessage, res: ServerResponse) => {
    // Reject browser-originated requests (DNS rebinding / CSRF) and bad tokens.
    if (req.headers.origin || !authorised(req, token)) {
      res.writeHead(401, { 'content-type': 'application/json' }).end(JSON.stringify({ error: 'unauthorized' }));
      return;
    }
    if (!req.url?.startsWith('/mcp')) {
      res.writeHead(404).end();
      return;
    }
    served++;
    if (req.method !== 'POST') {
      // Stateless server: no standalone SSE stream, no session deletion.
      res.writeHead(405, { allow: 'POST' }).end();
      return;
    }
    try {
      const body = await readBody(req);
      const mcp = factory();
      const transport = new StreamableHTTPServerTransport({ sessionIdGenerator: undefined, enableJsonResponse: true });
      res.on('close', () => {
        void transport.close();
        void mcp.close();
      });
      await mcp.connect(transport);
      await transport.handleRequest(req, res, body);
    } catch (err) {
      if (!res.headersSent)
        res.writeHead(500, { 'content-type': 'application/json' }).end(JSON.stringify({ jsonrpc: '2.0', error: { code: -32603, message: (err as Error).message }, id: null }));
    }
  });
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
  const port = (server.address() as { port: number }).port;
  return {
    url: `http://127.0.0.1:${port}/mcp`,
    token,
    port,
    requests: () => served,
    close: () =>
      new Promise<void>((resolve) => {
        server.closeAllConnections?.();
        server.close(() => resolve());
      }),
  };
}

/** The --mcp-config JSON handed to claude. */
export function mcpConfigFor(handle: McpHttpHandle): object {
  return {
    mcpServers: {
      workbook: { type: 'http', url: handle.url, headers: { Authorization: `Bearer ${handle.token}` } },
    },
  };
}
