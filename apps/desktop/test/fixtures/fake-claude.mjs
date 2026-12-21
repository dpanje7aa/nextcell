#!/usr/bin/env node
// Fake `claude` CLI for tests. Replays a recorded NDJSON stream; for every
// tool_use it makes the REAL MCP call against the app (using --mcp-config)
// and emits a tool_result with the real output.
//
// Env: FAKE_CLAUDE_MODE = replay (default) | logged-out | rate-limit | crash
//      FAKE_CLAUDE_RECORDING = path to NDJSON (default recorded-build.ndjson)
//      FAKE_CLAUDE_ARGS_LOG = file to append argv JSON to (for assertions)
//      FAKE_CLAUDE_DELAY_MS = delay between events (default 15)
import { appendFileSync, readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createInterface } from 'node:readline';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js';

const here = dirname(fileURLToPath(import.meta.url));
const args = process.argv.slice(2);
const mode = process.env.FAKE_CLAUDE_MODE || 'replay';
if (process.env.FAKE_CLAUDE_ARGS_LOG) appendFileSync(process.env.FAKE_CLAUDE_ARGS_LOG, JSON.stringify(args) + '\n');
// FAKE_CLAUDE_ENV_LOG = file to append the memory-related environment to (for assertions)
if (process.env.FAKE_CLAUDE_ENV_LOG)
  appendFileSync(
    process.env.FAKE_CLAUDE_ENV_LOG,
    JSON.stringify({ CLAUDE_CODE_DISABLE_CLAUDE_MDS: process.env.CLAUDE_CODE_DISABLE_CLAUDE_MDS, CLAUDE_CODE_DISABLE_AUTO_MEMORY: process.env.CLAUDE_CODE_DISABLE_AUTO_MEMORY, cwd: process.cwd() }) + '\n',
  );

if (args[0] === '--version') {
  console.log('2.1.353 (Claude Code, fake)');
  process.exit(0);
}
if (args[0] === 'auth' && args[1] === 'status') {
  console.log(JSON.stringify({ loggedIn: mode !== 'logged-out', authMethod: mode === 'logged-out' ? 'none' : 'claude.ai' }));
  process.exit(mode === 'logged-out' ? 1 : 0);
}

const flag = (name) => {
  const i = args.indexOf(name);
  return i >= 0 ? args[i + 1] : undefined;
};
const delay = Number(process.env.FAKE_CLAUDE_DELAY_MS ?? 15);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const emit = (o) => process.stdout.write(JSON.stringify(o) + '\n');

const rl = createInterface({ input: process.stdin });
const lines = [];
let waiter = null;
let stdinClosed = false;
rl.on('line', (l) => {
  lines.push(l);
  waiter?.();
});
rl.on('close', () => {
  stdinClosed = true;
  waiter?.();
});
const nextLine = () =>
  new Promise((resolve) => {
    const check = () => {
      if (lines.length) return resolve(lines.shift());
      if (stdinClosed) return resolve(null);
      waiter = check;
    };
    check();
  });

const first = await nextLine();
// The app asks which models the CLI offers (stream-json `initialize` control request); no prompt is involved.
if (first && JSON.parse(first).type === 'control_request') {
  const req = JSON.parse(first);
  const lv = ['low', 'medium', 'high', 'xhigh', 'max'];
  emit({
    type: 'control_response',
    response: {
      subtype: 'success',
      request_id: req.request_id,
      response: {
        commands: [],
        models: [
          { value: 'default', resolvedModel: 'claude-opus-5-5', displayName: 'Default (recommended)', supportsEffort: true, supportedEffortLevels: lv },
          { value: 'claude-fable-5-2', resolvedModel: 'claude-fable-5-2', displayName: 'Fable 5.2', supportsEffort: true, supportedEffortLevels: lv },
          { value: 'sonnet', resolvedModel: 'claude-sonnet-5-5', displayName: 'Sonnet 5.5', supportsEffort: true, supportedEffortLevels: lv },
          { value: 'haiku', resolvedModel: 'claude-haiku-5-5', displayName: 'Haiku 5.5', supportsEffort: true, supportedEffortLevels: lv },
          { value: 'claude-haiku-4-5-20251001', displayName: 'Haiku 4.5', overflow: true },
        ],
      },
    },
  });
  await nextLine();
  process.exit(0);
}
const userText = first ? JSON.parse(first).message?.content : '';
const sessionId = flag('--resume') || 'fake-session-0001';

if (mode === 'rate-limit') {
  emit({ type: 'system', subtype: 'init', session_id: sessionId, model: 'claude-fake', tools: [], mcp_servers: [{ name: 'workbook', status: 'connected' }] });
  emit({ type: 'rate_limit_event', rate_limit_info: { status: 'rejected', resetsAt: Math.floor(Date.now() / 1000) + 3600, rateLimitType: 'five_hour' }, session_id: sessionId });
  emit({ type: 'result', subtype: 'error_during_execution', is_error: true, session_id: sessionId, result: "Claude AI usage limit reached", total_cost_usd: 0, num_turns: 0, permission_denials: [] });
  await nextLine();
  process.exit(1);
}
if (mode === 'crash') {
  process.stderr.write('fatal: something broke\n');
  process.exit(3);
}

// replay
const cfg = JSON.parse(readFileSync(flag('--mcp-config'), 'utf8'));
const server = cfg.mcpServers.workbook;
const client = new Client({ name: 'fake-claude', version: '0.0.1' });
await client.connect(new StreamableHTTPClientTransport(new URL(server.url), { requestInit: { headers: server.headers } }));

const recording = process.env.FAKE_CLAUDE_RECORDING || join(here, 'recorded-build.ndjson');
const events = readFileSync(recording, 'utf8').split('\n').filter(Boolean).map((l) => JSON.parse(l));
// A resumed follow-up turn: short reply, no tools.
const replay = flag('--resume')
  ? [
      { type: 'system', subtype: 'init', session_id: sessionId, model: 'claude-fake', tools: [], mcp_servers: [{ name: 'workbook', status: 'connected' }] },
      { type: 'assistant', message: { id: 'msg_resume', role: 'assistant', content: [{ type: 'text', text: `Resumed session. You said: ${userText}` }] } },
      { type: 'result', subtype: 'success', is_error: false, total_cost_usd: 0.01, duration_ms: 500, num_turns: 1, result: 'ok', permission_denials: [] },
    ]
  : events;

for (const ev of replay) {
  ev.session_id = sessionId;
  if (ev.type === 'user' && Array.isArray(ev.message?.content) && ev.message.content.some((b) => b.type === 'tool_result')) continue;
  emit(ev);
  await sleep(delay);
  if (ev.type === 'assistant') {
    for (const block of ev.message?.content ?? []) {
      if (block.type !== 'tool_use') continue;
      const name = block.name.replace(/^mcp__workbook__/, '');
      let content;
      let isError = false;
      try {
        const res = await client.callTool({ name, arguments: block.input ?? {} });
        content = res.content;
        isError = Boolean(res.isError);
      } catch (e) {
        content = [{ type: 'text', text: `MCP error: ${e.message}` }];
        isError = true;
      }
      emit({ type: 'user', session_id: sessionId, message: { role: 'user', content: [{ tool_use_id: block.id, type: 'tool_result', content, ...(isError ? { is_error: true } : {}) }] } });
      await sleep(delay);
    }
  }
}
await client.close();
// Like the real CLI in stream-json mode: wait for stdin to close.
while ((await nextLine()) !== null) {}
process.exit(0);
