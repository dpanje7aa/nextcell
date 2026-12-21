#!/usr/bin/env node
// stdio <-> HTTP bridge for the app's workbook MCP server, for ACP agents that
// can only start stdio MCP servers. Started by the agent (command = Electron's
// node, ELECTRON_RUN_AS_NODE=1) with NEXTCELL_MCP_URL and NEXTCELL_MCP_TOKEN.
// Each JSON-RPC message read from stdin is POSTed to the app's 127.0.0.1
// endpoint; JSON responses are written back to stdout, one per line. Uses only
// Node built-ins; reads and writes nothing else.
import { createInterface } from 'node:readline';

const url = process.env.NEXTCELL_MCP_URL;
const token = process.env.NEXTCELL_MCP_TOKEN;
if (!url || !token || !/^http:\/\/127\.0\.0\.1:\d+\/mcp$/.test(url)) {
  process.stderr.write('nextcell mcp bridge: NEXTCELL_MCP_URL (127.0.0.1 only) and NEXTCELL_MCP_TOKEN are required\n');
  process.exit(2);
}

const out = (o) => process.stdout.write(`${JSON.stringify(o)}\n`);
let chain = Promise.resolve();

async function forward(line) {
  let msg;
  try {
    msg = JSON.parse(line);
  } catch {
    return;
  }
  try {
    const res = await fetch(url, {
      method: 'POST',
      headers: { authorization: `Bearer ${token}`, 'content-type': 'application/json', accept: 'application/json, text/event-stream' },
      body: JSON.stringify(msg),
    });
    if (res.status === 202 || res.status === 204) return;
    const text = await res.text();
    if (!text.trim()) return;
    let body;
    try {
      body = JSON.parse(text);
    } catch {
      // An SSE body: take the data lines.
      for (const l of text.split('\n')) if (l.startsWith('data:')) out(JSON.parse(l.slice(5)));
      return;
    }
    for (const m of Array.isArray(body) ? body : [body]) out(m);
  } catch (err) {
    if (msg && msg.id !== undefined && msg.id !== null) out({ jsonrpc: '2.0', id: msg.id, error: { code: -32603, message: `NextCell is not reachable: ${err.message}` } });
  }
}

createInterface({ input: process.stdin }).on('line', (line) => {
  if (!line.trim()) return;
  // In order: MCP clients expect initialize before tools/list.
  chain = chain.then(() => forward(line));
});
