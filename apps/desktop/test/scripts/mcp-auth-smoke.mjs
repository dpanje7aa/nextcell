// Diagnostic: does the real `claude` CLI connect to a Streamable HTTP MCP server
// that requires a bearer token passed through --mcp-config headers?
// Usage: node test/scripts/mcp-auth-smoke.mjs   (spends a few cents with haiku)
import { createServer } from 'node:http';
import { spawn } from 'node:child_process';
import { mkdtempSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StreamableHTTPServerTransport } from '@modelcontextprotocol/sdk/server/streamableHttp.js';

const token = 'tok-' + Math.random().toString(36).slice(2);
let pinged = 0;
let unauth = 0;
const http = createServer(async (req, res) => {
  if (req.headers.authorization !== `Bearer ${token}`) {
    unauth++;
    res.writeHead(401).end();
    return;
  }
  if (req.method !== 'POST') return res.writeHead(405).end();
  const chunks = [];
  for await (const c of req) chunks.push(c);
  const body = JSON.parse(Buffer.concat(chunks).toString());
  const mcp = new McpServer({ name: 'workbook', version: '0.0.1' });
  mcp.registerTool('ping', { description: 'Returns pong', inputSchema: {} }, async () => {
    pinged++;
    return { content: [{ type: 'text', text: 'pong-42' }] };
  });
  const t = new StreamableHTTPServerTransport({ sessionIdGenerator: undefined, enableJsonResponse: true });
  res.on('close', () => { t.close(); mcp.close(); });
  await mcp.connect(t);
  await t.handleRequest(req, res, body);
});
await new Promise((r) => http.listen(0, '127.0.0.1', r));
const port = http.address().port;
const dir = mkdtempSync(join(tmpdir(), 'mcp-smoke-'));
const cfg = join(dir, 'mcp.json');
writeFileSync(cfg, JSON.stringify({ mcpServers: { workbook: { type: 'http', url: `http://127.0.0.1:${port}/mcp`, headers: { Authorization: `Bearer ${token}` } } } }));
const args = [
  '-p', '--input-format', 'stream-json', '--output-format', 'stream-json', '--verbose',
  '--model', 'haiku', '--tools', '', '--strict-mcp-config', '--mcp-config', cfg, '--setting-sources', '',
  '--disable-slash-commands', '--allowedTools', 'mcp__workbook__*', '--permission-mode', 'dontAsk',
  '--permission-prompts', 'none', '--restricted', '--max-budget-usd', '0.2', '--no-session-persistence',
];
const child = spawn(process.env.CLAUDE_BIN || 'claude', args, { cwd: dir, stdio: ['pipe', 'pipe', 'pipe'] });
child.stdin.write(JSON.stringify({ type: 'user', message: { role: 'user', content: 'Call the mcp__workbook__ping tool once and reply with exactly what it returned.' } }) + '\n');
let buf = '';
const types = [];
child.stdout.on('data', (d) => {
  buf += d;
  let i;
  while ((i = buf.indexOf('\n')) >= 0) {
    const line = buf.slice(0, i);
    buf = buf.slice(i + 1);
    if (!line.trim()) continue;
    const ev = JSON.parse(line);
    types.push(ev.type + (ev.subtype ? '/' + ev.subtype : ''));
    if (ev.type === 'system' && ev.subtype === 'init') console.log('init mcp_servers:', JSON.stringify(ev.mcp_servers), 'tools:', ev.tools);
    if (ev.type === 'assistant' || ev.type === 'user') console.log(ev.type, JSON.stringify(ev.message?.content).slice(0, 400));
    if (ev.type === 'result') {
      console.log('result:', JSON.stringify({ subtype: ev.subtype, is_error: ev.is_error, cost: ev.total_cost_usd, result: ev.result, denials: ev.permission_denials }));
      child.stdin.end();
    }
  }
});
child.stderr.on('data', (d) => process.stderr.write('[stderr] ' + d));
child.on('exit', (code) => {
  console.log('exit', code, 'pinged', pinged, 'unauthorised requests', unauth, 'event types', [...new Set(types)].join(','));
  http.close();
});
