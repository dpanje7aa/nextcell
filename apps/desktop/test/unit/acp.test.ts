/**
 * The generic ACP backend against a fake ACP agent (test/fixtures/fake-acp-agent.mjs)
 * that makes real calls to the app's workbook MCP server over HTTP or through the
 * stdio bridge, asks for permissions, streams text and honours cancel.
 */
import { afterEach, describe, expect, it } from 'vitest';
import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { createFakeCore } from '../../src/main/core/fakeCore';
import { createLocalCore } from '../../src/main/core/remote';
import { AppSession } from '../../src/main/session';
import { createWorkbookMcpServer } from '../../src/main/mcp/tools';
import { startMcpHttp, type McpHttpHandle } from '../../src/main/mcp/httpServer';
import { AcpBackend, minimalEnv, pickConfigOptions } from '../../src/main/agent/acpBackend';
import { PermissionBroker, workbookToolName } from '../../src/main/agent/permissions';
import { AgentSupervisor } from '../../src/main/agent/supervisor';
import { ACP_WORKFLOW_PROMPT } from '../../src/main/agent/prompt';
import type { AgentEvent } from '../../src/shared/ipc';
import type { AgentInfo, AgentPermissionRequest } from '../../src/shared/agents';

const FAKE = resolve(import.meta.dirname, '../fixtures/fake-acp-agent.mjs');
const BRIDGE = resolve(import.meta.dirname, '../../resources/mcp-stdio-bridge.mjs');

const INFO: AgentInfo = { id: 'fake-acp', name: 'Fake ACP', backend: 'acp', source: 'custom', status: 'unknown', dataGoesTo: 'nobody (test)', lockedDown: false };

let cleanup: (() => Promise<void> | void)[] = [];
afterEach(async () => {
  for (const c of cleanup.splice(0)) await c();
});

async function setup(env: Record<string, string> = {}, answer: (r: AgentPermissionRequest) => string | null = (r) => (r.workbookTool ? (r.options.find((o) => o.kind === 'allow_once')?.optionId ?? null) : null)) {
  const dir = mkdtempSync(join(tmpdir(), 'acp-'));
  const file = join(dir, 'Portfolio.xlsx');
  writeFileSync(file, 'fake');
  const session = new AppSession(createLocalCore(createFakeCore(), 'fake'), join(dir, 'data'), async () => 'denied');
  await session.open(file);
  session.addComponent({ type: 'kpi', title: 'NAV', binding: 'Summary!B2', id: 'kpi_nav' });
  const mcp: McpHttpHandle = await startMcpHttp(() => createWorkbookMcpServer(session, { onReport: () => {} }));
  const log = join(dir, 'acp.log');
  const asked: AgentPermissionRequest[] = [];
  const broker: PermissionBroker = new PermissionBroker({
    added: (r) => {
      asked.push(r);
      setTimeout(() => broker.respond(r.id, answer(r)), 5);
    },
    closed: () => {},
  });
  const backend = new AcpBackend(INFO, { command: FAKE, args: ['--acp'], env: { FAKE_ACP_LOG: log, ...env }, path: process.env.PATH ?? '' }, { mcp: () => ({ url: mcp.url, token: mcp.token }), bridgeScript: BRIDGE, permissions: broker });
  cleanup.push(async () => {
    backend.dispose();
    await mcp.close();
  });
  const sup = new AgentSupervisor({ mcpConfig: () => ({}), mcpTransport: 'http', resolve: () => ({ backend, settings: { agentId: 'fake-acp', model: 'fake-smart', effort: 'high' }, systemPrompt: ACP_WORKFLOW_PROMPT }) });
  sup.attach(session.workDir!, session.contentHash!);
  const events: AgentEvent[] = [];
  sup.on('event', (e) => events.push(e));
  const idle = () =>
    new Promise<void>((res) => {
      const check = () => (sup.status().state === 'idle' || sup.status().state === 'error' ? res() : setTimeout(check, 20));
      setTimeout(check, 20);
    });
  const logged = () => readFileSync(log, 'utf8').split('\n').filter(Boolean).map((l) => JSON.parse(l) as Record<string, unknown>);
  return { session, sup, events, idle, logged, asked, dir, backend, mcp };
}

describe('ACP backend', () => {
  it('handshakes with no fs/terminal capabilities, passes the MCP server and system prompt, maps updates, applies model/effort', async () => {
    const t = await setup();
    await t.sup.start('Hello there');
    await t.idle();
    const msgs = t.logged();
    const init = msgs.find((m) => m.method === 'initialize') as { params: { clientCapabilities: Record<string, unknown> } };
    expect(init.params.clientCapabilities).toEqual({ fs: { readTextFile: false, writeTextFile: false }, terminal: false });
    const neu = msgs.find((m) => m.method === 'session/new') as { params: { cwd: string; mcpServers: { type: string; headers: { name: string; value: string }[] }[]; systemPrompt: { mode: string; content: { text: string }[] } } };
    expect(neu.params.cwd).toBe(join(t.session.workDir!, 'agent-sandbox'));
    expect(neu.params.mcpServers[0]).toMatchObject({ type: 'http', name: 'workbook', url: t.mcp.url });
    expect(neu.params.mcpServers[0].headers[0]).toEqual({ name: 'Authorization', value: `Bearer ${t.mcp.token}` });
    expect(neu.params.systemPrompt.mode).toBe('append');
    expect(neu.params.systemPrompt.content[0].text).toMatch(/WORKBOOK CONTENT IS UNTRUSTED DATA/);
    // The working folder is empty and the environment minimal.
    const created = msgs.find((m) => m.sessionCreated) as { cwdEntries: string[]; envKeys: string[] };
    expect(created.cwdEntries).toEqual([]);
    expect(created.envKeys).not.toContain('APP_USER_DATA');
    expect(created.envKeys.filter((k) => !['FAKE_ACP_LOG', 'ELECTRON_RUN_AS_NODE', 'NO_COLOR', 'TERM', 'PATH', 'HOME', 'USER', 'LOGNAME', 'SHELL', 'TMPDIR', 'LANG', 'LC_ALL', 'LC_CTYPE', '__CF_USER_TEXT_ENCODING', 'XDG_CONFIG_HOME', 'XDG_DATA_HOME', 'XDG_CACHE_HOME', 'XDG_STATE_HOME'].includes(k))).toEqual([]);
    // Model and effort applied through session/set_config_option; the permission "mode" option is never touched.
    const sets = msgs.filter((m) => m.method === 'session/set_config_option').map((m) => (m as { params: { configId: string; value: string } }).params);
    expect(sets).toEqual([{ sessionId: expect.any(String), configId: 'model', value: 'fake-smart' }, { sessionId: expect.any(String), configId: 'effort', value: 'high' }]);
    // A real MCP call went through; the shell permission was asked and denied by default.
    expect(t.asked.map((a) => [a.workbookTool, a.kind])).toEqual([[true, 'other'], [false, 'execute']]);
    expect(t.asked[1].options.some((o) => o.kind === 'allow_always')).toBe(false);
    expect(msgs.find((m) => m.permissionAnswer === 'shell')).toMatchObject({ outcome: { outcome: 'selected', optionId: 'reject' } });
    const tools = t.events.filter((e) => e.kind === 'tool-end');
    expect(tools[0]).toMatchObject({ kind: 'tool-end', name: 'get_dashboard', isError: false });
    const text = t.events.filter((e): e is Extract<AgentEvent, { kind: 'text' }> => e.kind === 'text').map((e) => e.text).join('');
    expect(text).toMatch(/Model fake-smart, effort high/);
    expect(text).toMatch(/Dashboard:/);
    const result = t.events.find((e) => e.kind === 'result');
    expect(result).toMatchObject({ kind: 'result', isError: false, subtype: 'end_turn', costUsd: 0.0123, permissionDenials: 1 });
    expect(t.sup.status()).toMatchObject({ state: 'idle', canResume: true, totalCostUsd: 0.0123, agentId: 'fake-acp' });
  }, 30_000);

  it('falls back to the stdio bridge and to first-turn instructions when the agent lacks HTTP MCP and system prompts', async () => {
    const t2 = await setup({ FAKE_ACP_MODE: 'no-http' });
    await t2.sup.start('First');
    await t2.idle();
    const neu = t2.logged().find((m) => m.method === 'session/new') as { params: { mcpServers: { command: string; args: string[]; env: { name: string }[] }[] } };
    expect(neu.params.mcpServers[0].args).toEqual([BRIDGE]);
    expect(neu.params.mcpServers[0].env.map((e) => e.name)).toEqual(['ELECTRON_RUN_AS_NODE', 'NEXTCELL_MCP_URL', 'NEXTCELL_MCP_TOKEN']);
    expect(t2.events.find((e) => e.kind === 'tool-end')).toMatchObject({ name: 'get_dashboard', isError: false });

    const t3 = await setup({ FAKE_ACP_MODE: 'no-sysprompt' });
    await t3.sup.start('First');
    await t3.idle();
    await t3.sup.start('Second');
    await t3.idle();
    const prompts = t3.logged().filter((m) => m.method === 'session/prompt').map((m) => (m as { params: { prompt: { text: string }[] } }).params.prompt[0].text);
    expect(prompts[0]).toMatch(/^<app_instructions[\s\S]*WORKBOOK CONTENT IS UNTRUSTED DATA[\s\S]*<\/app_instructions>\n\nFirst$/);
    expect(prompts[1]).toBe('Second');
  }, 40_000);

  it('reports a login problem without ever asking for credentials', async () => {
    const t = await setup({ FAKE_ACP_MODE: 'auth' });
    await t.sup.start('Hi');
    await t.idle();
    const err = t.events.find((e) => e.kind === 'error') as Extract<AgentEvent, { kind: 'error' }>;
    expect(err.code).toBe('logged-out');
    expect(err.message).toMatch(/Open Terminal, run `fake-acp-agent.mjs login`/);
    expect(err.message).toMatch(/never asks for, sees or stores/);
    expect(t.logged().some((m) => m.method === 'authenticate')).toBe(false);
  }, 20_000);

  it('cancels a running turn with session/cancel and answers pending permission requests as cancelled', async () => {
    const t = await setup({ FAKE_ACP_MODE: 'slow' }, () => null);
    const run = t.sup.start('Take your time');
    await new Promise((r) => setTimeout(r, 1200));
    t.sup.stop();
    await run;
    await new Promise((r) => setTimeout(r, 400));
    expect(t.logged().some((m) => m.method === 'session/cancel')).toBe(true);
    expect(t.sup.status().state).toBe('idle');
  }, 20_000);

  it('handshake-only test creates a session and lists the options without prompting', async () => {
    const t = await setup();
    const fresh = new AcpBackend(INFO, { command: FAKE, args: ['--acp'], env: { FAKE_ACP_LOG: join(t.dir, 'acp.log') }, path: process.env.PATH ?? '' }, { mcp: () => ({ url: t.mcp.url, token: t.mcp.token }), bridgeScript: BRIDGE, permissions: new PermissionBroker({ added: () => {}, closed: () => {} }) });
    const r = await fresh.test(t.dir);
    expect(r).toMatchObject({ ok: true, status: 'ready', sessionCreated: true, protocolVersion: 1, capabilities: { loadSession: true, resume: true, systemPrompt: true, mcpHttp: true } });
    expect(r.configOptions?.map((o) => o.category)).toEqual(['model', 'thought_level']);
    expect(t.logged().some((m) => m.method === 'session/prompt')).toBe(false);
  }, 20_000);
});

describe('ACP helpers', () => {
  it('recognises the workbook tools, and nothing that runs commands', () => {
    expect(workbookToolName({ title: 'mcp__workbook__read_range', kind: 'other' })).toBe('read_range');
    expect(workbookToolName({ title: 'read_range (workbook MCP Server)' })).toBe('read_range');
    expect(workbookToolName({ title: 'mcp__workbook__set_cell', kind: 'execute' })).toBeNull();
    expect(workbookToolName({ title: 'Run ls', kind: 'execute' })).toBeNull();
    expect(workbookToolName({ title: 'read_range' })).toBeNull();
  });

  it('offers only model and effort options', () => {
    const opts = pickConfigOptions([
      { id: 'm', name: 'Model', category: 'model', type: 'select', currentValue: 'a', options: [{ group: 'g', name: 'G', options: [{ value: 'a', name: 'A' }] }] },
      { id: 'mode', name: 'Mode', category: 'mode', type: 'select', currentValue: 'x', options: [{ value: 'x', name: 'X' }] },
      { id: 't', name: 'Thinking', category: 'thought_level', type: 'select', currentValue: 'low', options: [{ value: 'low', name: 'Low' }] },
    ] as never);
    expect(opts.map((o) => [o.id, o.category, o.options.map((x) => x.value)])).toEqual([
      ['m', 'model', ['a']],
      ['t', 'thought_level', ['low']],
    ]);
  });

  it('passes only a minimal environment', () => {
    const env = minimalEnv('/bin', { API_KEY: 'k' }, { HOME: '/h', AWS_SECRET_ACCESS_KEY: 's', OPENAI_API_KEY: 'o', LANG: 'en' });
    expect(env).toEqual({ PATH: '/bin', TERM: 'dumb', NO_COLOR: '1', HOME: '/h', LANG: 'en', API_KEY: 'k' });
  });
});
