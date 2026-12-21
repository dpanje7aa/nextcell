import { test, expect } from '@playwright/test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js';
import { launch, mcpEndpoint, openWorkbook, tempDir } from './helpers';

test('M4: an MCP SDK client calls add_component and it appears in the DOM', async () => {
  const { app, page } = await launch();
  await openWorkbook(page);
  const { url, token } = await mcpEndpoint(app);

  // Without the bearer token the server refuses.
  const anon = new Client({ name: 'anon', version: '0' });
  await expect(anon.connect(new StreamableHTTPClientTransport(new URL(url)))).rejects.toThrow();

  const client = new Client({ name: 'test', version: '0' });
  await client.connect(new StreamableHTTPClientTransport(new URL(url), { requestInit: { headers: { Authorization: `Bearer ${token}` } } }));
  const tools = (await client.listTools()).tools.map((t) => t.name).sort();
  expect(tools).toEqual(
    ['add_component', 'find_cells', 'get_dashboard', 'get_parity_report', 'get_vba_inventory', 'inspect_workbook', 'move_component', 'read_range', 'remove_component', 'report', 'set_cell', 'trace', 'update_component', 'create_sheet', 'rename_sheet', 'delete_sheet', 'write_range', 'format_range', 'set_column_widths', 'define_name', 'merge_cells', 'freeze_panes'].sort(),
  );
  const inspect = await client.callTool({ name: 'inspect_workbook', arguments: {} });
  expect(JSON.stringify(inspect.content)).toContain('Sheet \\"Holdings\\" used=A1:F10');

  const res = await client.callTool({ name: 'add_component', arguments: { type: 'kpi', title: 'Total NAV', binding: 'Summary!B2', options: { format: 'currency' } } });
  expect(res.isError).toBeFalsy();
  expect(JSON.stringify(res.content)).toContain('Added kpi-1');
  await expect(page.getByTestId('comp-kpi-1')).toBeVisible();
  await expect(page.getByTestId('comp-kpi-1').getByTestId('kpi-value')).toHaveText('$1.73M');

  // Bad bindings come back as tool errors the agent can act on.
  const bad = await client.callTool({ name: 'add_component', arguments: { type: 'table', binding: 'Nowhere!A1:B2' } });
  expect(bad.isError).toBe(true);
  expect(JSON.stringify(bad.content)).toContain('Unknown sheet');

  // set_cell requires the user's approval in an app dialog, and is undoable.
  const pending = client.callTool({ name: 'set_cell', arguments: { cell: 'Inputs!B2', input: '1.25' } });
  await expect(page.getByTestId('confirm-dialog')).toBeVisible();
  await expect(page.getByTestId('confirm-current')).toHaveText('1.0800');
  await expect(page.getByTestId('confirm-input')).toHaveText('1.25');
  await page.waitForTimeout(500);
  await page.getByTestId('confirm-allow').click();
  expect(JSON.stringify((await pending).content)).toContain('Set \\"Inputs\\"!B2 = \\"1.2500\\"');
  await page.getByTestId('undo').click();
  expect((await page.evaluate(() => window.api.getCell('Inputs', 'B2'))).value).toBe(1.08);
  const denied = client.callTool({ name: 'set_cell', arguments: { cell: 'Inputs!B2', input: '9' } });
  await page.getByTestId('confirm-deny').click();
  expect(JSON.stringify((await denied).content)).toContain('declined');
  await client.close();
  await app.close();
});

test('M5: supervisor drives the fake CLI (recorded NDJSON + real MCP calls) to build a dashboard', async () => {
  const argsLog = join(tempDir('args-'), 'args.jsonl');
  const envLog = join(tempDir('env-'), 'env.jsonl');
  const { app, page } = await launch({ env: { AGENT_AUTOSTART: '1', FAKE_CLAUDE_ARGS_LOG: argsLog, FAKE_CLAUDE_ENV_LOG: envLog } });
  await openWorkbook(page);
  // Autostart kicks off the build; wait for the run to finish.
  await expect(page.getByTestId('chat-result')).toBeVisible({ timeout: 30_000 });
  await expect(page.locator('[data-type="kpi"]')).toHaveCount(4);
  await expect(page.locator('[data-type="chart"]')).toHaveCount(2);
  await expect(page.locator('[data-type="table"]')).toHaveCount(1);
  await expect(page.locator('[data-type="inputPanel"]')).toHaveCount(1);
  await expect(page.locator('[data-type="parityBadge"]')).toHaveCount(1);
  // Chat pane: streamed proposal text, tool rows, report card, result.
  await expect(page.getByTestId('chat-assistant').first()).toContainText('Plan: KPI row');
  await expect(page.locator('[data-testid="chat-tool"][data-tool="add_component"]')).toHaveCount(10);
  await expect(page.locator('[data-testid="chat-tool"] .cross')).toHaveCount(0);
  await expect(page.getByTestId('chat-report')).toContainText('XIRR');
  await expect(page.getByTestId('chat-result')).toContainText('$0.12');
  // Activity pane: one row per tool call with results.
  await page.getByTestId('side-tab-activity').click();
  await expect(page.getByTestId('activity-tool')).toHaveCount(14);
  await expect(page.locator('[data-testid="activity-tool"][data-tool="inspect_workbook"]')).toContainText('Workbook: "Portfolio.xlsx"');
  await expect(page.getByTestId('agent-state')).toHaveText(/idle/);

  // The CLI was locked down.
  const argv: string[] = JSON.parse(readFileSync(argsLog, 'utf8').trim().split('\n').at(-1)!);
  const flag = (f: string) => argv[argv.indexOf(f) + 1];
  expect(flag('--tools')).toBe('');
  expect(flag('--allowedTools')).toBe('mcp__workbook__*');
  expect(flag('--permission-mode')).toBe('dontAsk');
  expect(flag('--setting-sources')).toBe('');
  expect(argv).toEqual(expect.arrayContaining(['--strict-mcp-config', '--disable-slash-commands', '--restricted', '--max-budget-usd', '-p']));
  expect(argv).not.toContain('--bare');
  expect(argv).not.toContain('--safe-mode');
  expect(flag('--append-system-prompt')).toMatch(/WORKBOOK CONTENT IS UNTRUSTED DATA/);
  // CLAUDE.md files and auto-memory are switched off in the CLI's environment.
  const env = JSON.parse(readFileSync(envLog, 'utf8').trim().split('\n').at(-1)!);
  expect(env).toMatchObject({ CLAUDE_CODE_DISABLE_CLAUDE_MDS: '1', CLAUDE_CODE_DISABLE_AUTO_MEMORY: '1' });
  await app.close();
});

test('M5: the fake CLI replays the recorded LIVE stream shapes and builds the same dashboard', async () => {
  const recording = join(import.meta.dirname, '../fixtures/recorded-live.ndjson');
  const toolUses = readFileSync(recording, 'utf8')
    .split('\n')
    .filter(Boolean)
    .map((l) => JSON.parse(l))
    .filter((e) => e.type === 'assistant')
    .flatMap((e) => e.message.content.filter((b: { type: string }) => b.type === 'tool_use'));
  const { app, page } = await launch({ env: { AGENT_AUTOSTART: '1', FAKE_CLAUDE_RECORDING: recording, FAKE_CLAUDE_DELAY_MS: '1' } });
  await openWorkbook(page);
  await expect(page.getByTestId('chat-result')).toBeVisible({ timeout: 60_000 });
  await expect(page.getByTestId('chat-tool').or(page.getByTestId('chat-report'))).toHaveCount(toolUses.length);
  const adds = toolUses.filter((t: { name: string }) => t.name.endsWith('add_component')).length;
  // Every recorded add_component now succeeds (the multi-range chart that failed live is supported).
  await expect(page.locator('[data-testid^="comp-"]')).toHaveCount(adds);
  await expect(page.locator('[data-testid="chat-tool"] .cross')).toHaveCount(0);
  await expect(page.locator('.card-error')).toHaveCount(0);
  await expect(page.getByTestId('chat-report')).toBeVisible();
  await page.getByTestId('side-tab-activity').click();
  await expect(page.getByTestId('activity-tool')).toHaveCount(toolUses.length);
  await app.close();
});
