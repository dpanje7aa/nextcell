#!/usr/bin/env node
// Fake ACP agent for tests. Speaks ACP v1 (JSON-RPC over stdio), connects to
// the MCP server the client passes in session/new (HTTP with headers, or the
// stdio bridge) and makes REAL workbook tool calls, issues permission
// requests, streams text, and honours session/cancel.
//
// Env: FAKE_ACP_LOG      file to append every received message to (JSON lines)
//      FAKE_ACP_MODE     normal (default) | auth (session/new -> -32000) | no-http (no HTTP MCP capability)
//                        | no-sysprompt (no systemPrompt capability) | slow (waits ~20 s in the turn, cancellable)
//      FAKE_ACP_DELAY_MS delay between streamed chunks (default 10)
import { appendFileSync, readdirSync } from 'node:fs';
import { createInterface } from 'node:readline';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';

if (process.argv.includes('--version')) {
  console.log('fake-acp-agent 0.3.0');
  process.exit(0);
}
if (process.argv.includes('--help')) {
  console.log('fake-acp-agent: --acp  start in ACP mode');
  process.exit(0);
}

const mode = process.env.FAKE_ACP_MODE || 'normal';
const delay = Number(process.env.FAKE_ACP_DELAY_MS ?? 10);
const log = (o) => process.env.FAKE_ACP_LOG && appendFileSync(process.env.FAKE_ACP_LOG, JSON.stringify(o) + '\n');
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const send = (o) => process.stdout.write(JSON.stringify({ jsonrpc: '2.0', ...o }) + '\n');

let nextId = 1000;
const waiting = new Map();
const request = (method, params) =>
  new Promise((resolve, reject) => {
    const id = nextId++;
    waiting.set(id, { resolve, reject });
    send({ id, method, params });
  });
const update = (sessionId, u) => send({ method: 'session/update', params: { sessionId, update: u } });

const sessions = new Map();
let cancelled = false;

async function connectMcp(servers) {
  const wb = (servers ?? []).find((s) => s.name === 'workbook');
  if (!wb) return null;
  const client = new Client({ name: 'fake-acp', version: '0.0.1' });
  if (wb.type === 'http') {
    const headers = Object.fromEntries((wb.headers ?? []).map((h) => [h.name, h.value]));
    await client.connect(new StreamableHTTPClientTransport(new URL(wb.url), { requestInit: { headers } }));
  } else {
    const env = Object.fromEntries((wb.env ?? []).map((e) => [e.name, e.value]));
    await client.connect(new StdioClientTransport({ command: wb.command, args: wb.args, env: { ...env, PATH: process.env.PATH } }));
  }
  return client;
}

const configOptions = (s) => [
  { id: 'model', name: 'Model', category: 'model', type: 'select', currentValue: s.model, options: [{ value: 'fake-fast', name: 'Fake Fast' }, { value: 'fake-smart', name: 'Fake Smart' }] },
  { id: 'effort', name: 'Thinking', category: 'thought_level', type: 'select', currentValue: s.effort, options: [{ value: 'low', name: 'Low' }, { value: 'high', name: 'High' }] },
  { id: 'mode', name: 'Mode', category: 'mode', type: 'select', currentValue: 'ask', options: [{ value: 'ask', name: 'Ask' }, { value: 'yolo', name: 'Bypass permissions' }] },
];

async function onPrompt(id, params) {
  const s = sessions.get(params.sessionId);
  if (!s) return send({ id, error: { code: -32602, message: 'unknown session' } });
  cancelled = false;
  const text = (params.prompt ?? []).filter((b) => b.type === 'text').map((b) => b.text).join('\n');
  s.turns++;
  const sid = params.sessionId;
  let toolText = '';
  // A real workbook tool call through the MCP server the client gave us.
  if (s.mcp) {
    update(sid, { sessionUpdate: 'tool_call', toolCallId: `t${s.turns}a`, title: 'mcp__workbook__get_dashboard', kind: 'other', status: 'in_progress', rawInput: {} });
    // Workbook tools ask once; "always allow workbook tools" makes later ones silent.
    const perm1 = await request('session/request_permission', {
      sessionId: sid,
      toolCall: { toolCallId: `t${s.turns}a`, title: 'mcp__workbook__get_dashboard', kind: 'other', rawInput: {} },
      options: [
        { optionId: 'allow', name: 'Allow', kind: 'allow_once' },
        { optionId: 'always', name: 'Always allow', kind: 'allow_always' },
        { optionId: 'reject', name: 'Reject', kind: 'reject_once' },
      ],
    });
    log({ permissionAnswer: 'workbook', outcome: perm1.outcome });
    if (perm1.outcome?.outcome === 'selected' && perm1.outcome.optionId !== 'reject') {
      const r = await s.mcp.callTool({ name: 'get_dashboard', arguments: {} });
      toolText = r.content?.[0]?.text ?? '';
      update(sid, { sessionUpdate: 'tool_call_update', toolCallId: `t${s.turns}a`, status: 'completed', content: [{ type: 'content', content: { type: 'text', text: toolText } }] });
    } else update(sid, { sessionUpdate: 'tool_call_update', toolCallId: `t${s.turns}a`, status: 'failed', content: [{ type: 'content', content: { type: 'text', text: 'Error: permission denied' } }] });
  }
  // The agent's own shell tool: the app must ask, and deny is the default.
  if (!process.env.FAKE_ACP_NO_SHELL) {
    update(sid, { sessionUpdate: 'tool_call', toolCallId: `t${s.turns}b`, title: 'Run ls ~', kind: 'execute', status: 'pending', rawInput: { command: 'ls ~' } });
    const perm = await request('session/request_permission', {
      sessionId: sid,
      toolCall: { toolCallId: `t${s.turns}b`, title: 'Run ls ~', kind: 'execute', rawInput: { command: 'ls ~' } },
      options: [
        { optionId: 'allow', name: 'Allow', kind: 'allow_once' },
        { optionId: 'always', name: 'Always allow', kind: 'allow_always' },
        { optionId: 'reject', name: 'Reject', kind: 'reject_once' },
      ],
    });
    log({ permissionAnswer: 'shell', outcome: perm.outcome });
    update(sid, { sessionUpdate: 'tool_call_update', toolCallId: `t${s.turns}b`, status: perm.outcome?.optionId === 'allow' ? 'completed' : 'failed', content: [{ type: 'content', content: { type: 'text', text: perm.outcome?.optionId === 'allow' ? '(fake: did not really run)' : 'denied' } }] });
  }
  if (mode === 'slow') {
    for (let i = 0; i < 200 && !cancelled; i++) await sleep(100);
    if (cancelled) return send({ id, result: { stopReason: 'cancelled' } });
  }
  // Echo back what the turn referred to, so the app can link it.
  const ids = [...new Set(text.match(/\b(?:kpi|table|chart|inputPanel|sheetView|text|section|parityBadge)[_-][\w-]+/g) ?? [])];
  const ranges = [...new Set(text.match(/"[^"\n]{1,40}"!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?/g) ?? [])].map((r) => r.replace(/^"([^"]+)"!/, (_m, sh) => (/^[A-Za-z_]\w*$/.test(sh) ? `${sh}!` : `'${sh}'!`)));
  const chunks = [
    `Model ${s.model}, effort ${s.effort}. `,
    ids.length ? `You selected ${ids.join(' and ')}` : 'No components selected',
    ranges.length ? ` and ${ranges.join(', ')}.` : '.',
    ` Dashboard: ${toolText.split('\n')[0].replace(/<[^>]+>/g, '').trim().slice(0, 60) || 'n/a'}`,
  ];
  for (const c of chunks) {
    if (cancelled) return send({ id, result: { stopReason: 'cancelled' } });
    update(sid, { sessionUpdate: 'agent_message_chunk', content: { type: 'text', text: c } });
    await sleep(delay);
  }
  update(sid, { sessionUpdate: 'usage_update', used: 1234, size: 200000, cost: { amount: 0.0123, currency: 'USD' } });
  send({ id, result: { stopReason: 'end_turn' } });
}

const rl = createInterface({ input: process.stdin });
rl.on('line', async (line) => {
  let msg;
  try {
    msg = JSON.parse(line);
  } catch {
    return;
  }
  log(msg);
  if (msg.id !== undefined && !msg.method) {
    const w = waiting.get(msg.id);
    waiting.delete(msg.id);
    if (w) msg.error ? w.reject(msg.error) : w.resolve(msg.result);
    return;
  }
  const { id, method, params } = msg;
  try {
    switch (method) {
      case 'initialize':
        return send({
          id,
          result: {
            protocolVersion: 1,
            agentInfo: { name: 'fake-acp-agent', title: 'Fake ACP Agent', version: '0.3.0' },
            agentCapabilities: {
              loadSession: true,
              promptCapabilities: { image: false, embeddedContext: true },
              mcpCapabilities: { http: mode !== 'no-http', sse: false },
              sessionCapabilities: { resume: {}, ...(mode === 'no-sysprompt' ? {} : { systemPrompt: {} }) },
            },
            authMethods: [{ id: 'login', name: 'Log in with the fake CLI', type: 'terminal', args: ['login'] }],
          },
        });
      case 'session/new':
      case 'session/resume':
      case 'session/load': {
        if (mode === 'auth') return send({ id, error: { code: -32000, message: 'Authentication required' } });
        const sessionId = method === 'session/new' ? `fake-acp-${Date.now().toString(36)}` : params.sessionId;
        const s = { model: 'fake-fast', effort: 'low', turns: 0, mcp: null, cwd: params.cwd, cwdEntries: readdirSync(params.cwd), systemPrompt: params.systemPrompt ?? null };
        log({ sessionCreated: sessionId, method, cwd: params.cwd, cwdEntries: s.cwdEntries, envKeys: Object.keys(process.env).sort(), systemPrompt: Boolean(params.systemPrompt) });
        s.mcp = await connectMcp(params.mcpServers);
        sessions.set(sessionId, s);
        return send({ id, result: method === 'session/new' ? { sessionId, configOptions: configOptions(s) } : { configOptions: configOptions(s) } });
      }
      case 'session/set_config_option': {
        const s = sessions.get(params.sessionId);
        if (params.configId === 'model') s.model = params.value;
        if (params.configId === 'effort') s.effort = params.value;
        return send({ id, result: { configOptions: configOptions(s) } });
      }
      case 'session/prompt':
        return void onPrompt(id, params).catch((e) => send({ id, error: { code: -32603, message: String(e?.message ?? e) } }));
      case 'session/cancel':
        cancelled = true;
        return;
      default:
        if (id !== undefined) send({ id, error: { code: -32601, message: `fake agent: no ${method}` } });
    }
  } catch (e) {
    if (id !== undefined) send({ id, error: { code: -32603, message: String(e?.message ?? e) } });
  }
});
