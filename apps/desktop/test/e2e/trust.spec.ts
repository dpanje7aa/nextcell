/**
 * Review fixes: no silent fake data, stale dashboards after the file changes,
 * the approval queue and its key handling, marking of Claude's own text, and
 * load-time parity caching with coalesced slider edits.
 */
import { test, expect, type ElectronApplication, type Page } from '@playwright/test';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js';
import { FIXTURES, launch, loadSpec, mcpEndpoint, openWorkbook, tempDir, WORKBOOK } from './helpers';
import { rewriteXlsx } from '../support/xlsx';

const spec = JSON.parse(readFileSync(join(FIXTURES, 'all-components.json'), 'utf8'));

async function mcpClient(app: ElectronApplication): Promise<Client> {
  const { url, token } = await mcpEndpoint(app);
  const client = new Client({ name: 'test', version: '0' });
  await client.connect(new StreamableHTTPClientTransport(new URL(url), { requestInit: { headers: { Authorization: `Bearer ${token}` } } }));
  return client;
}
const textOf = (r: unknown) => ((r as { content: { text: string }[] }).content ?? [])[0]?.text ?? '';
const cellValue = (page: Page, sheet: string, ref: string) => page.evaluate(([s, r]) => window.api.getCell(s, r).then((c) => c.value), [sheet, ref] as const);

test('fake core: only with CALC_CORE=fake, and then an unmissable TEST DATA banner', async () => {
  const { app, page } = await launch({ env: { CALC_CORE: 'fake' } });
  await openWorkbook(page);
  const banner = page.getByTestId('test-data-banner');
  await expect(banner).toBeVisible();
  await expect(banner).toContainText('TEST DATA');
  await expect(banner).toContainText('do not come from Portfolio.xlsx');
  await expect(page.getByTestId('core-kind')).toHaveText('fake');
  await expect(page.locator('.statusbar')).toContainText('TEST DATA');
  // The banner sits above the title bar, full width.
  const box = (await banner.boundingBox())!;
  expect(box.y).toBe(0);
  expect(box.width).toBeGreaterThan(1000);
  await page.screenshot({ path: join(import.meta.dirname, '../../screenshots/test-data-banner-light.png') });
  await app.close();
});

test('real core cannot load: a clear error and nothing opens (no fallback to the fake)', async () => {
  const { app, page } = await launch({ env: { CALC_CORE: 'fallback-please' } });
  const err = await page.evaluate((p) => window.api.openPath(p).then(() => null, (e: Error) => e.message), WORKBOOK);
  expect(err).toMatch(/calculation engine could not start/);
  expect(await page.evaluate(() => window.api.getState().then((s) => s.workbook))).toBeNull();
  await expect(page.getByTestId('dropzone')).toBeVisible();
  await expect(page.getByTestId('view-tabs')).toHaveCount(0);
  await expect(page.getByTestId('test-data-banner')).toHaveCount(0);
  await app.close();
});

test('stale dashboard: the file changed at the same path; banner, per-tile label check, no silent resume; keep / rebuild', async () => {
  const userData = tempDir();
  const dir = tempDir('stale-');
  const file = join(dir, 'Portfolio.xlsx');
  copyFileSync(WORKBOOK, file);
  const argsLog = join(tempDir('args-'), 'args.jsonl');

  // First launch: Claude (fake CLI replaying a recording) builds a dashboard; its session is saved.
  const first = await launch({ userData, env: { AGENT_AUTOSTART: '1', FAKE_CLAUDE_ARGS_LOG: argsLog } });
  await openWorkbook(first.page, file);
  await expect(first.page.getByTestId('chat-result')).toBeVisible({ timeout: 30_000 });
  await expect(first.page.getByTestId('stale-banner')).toHaveCount(0);
  await first.app.close();

  // Someone saves a different version over the file: Summary!B2 is now another line item.
  const changed = join(tempDir('changed-'), 'Portfolio.xlsx');
  rewriteXlsx(WORKBOOK, changed, 'xl/sharedStrings.xml', (x) => x.replace('Total NAV (USD)', 'Gross exposure (USD)'));
  copyFileSync(changed, file);

  const second = await launch({ userData, env: { FAKE_CLAUDE_ARGS_LOG: argsLog } });
  const page = second.page;
  await openWorkbook(page, file);
  const banner = page.getByTestId('stale-banner');
  await expect(banner).toBeVisible();
  await expect(banner).toHaveAttribute('data-reason', 'changed');
  await expect(banner).toContainText('This file has changed since this dashboard was built');
  await expect(banner).toContainText('will not be resumed');
  // Every bound tile shows what its cells are labelled now.
  const kpis = page.locator('[data-type="kpi"]');
  await expect(kpis).toHaveCount(4);
  const checks = page.getByTestId('binding-check');
  expect(await checks.count()).toBeGreaterThanOrEqual(8);
  await expect(page.locator('.binding-check-row[data-ref="Summary!B2"]').first()).toContainText('row “Gross exposure (USD)”');
  // The old conversation is not resumed.
  await expect(page.locator('.composer-row .grow')).toContainText('New session');
  await expect(page.getByTestId('chat-status').filter({ hasText: 'will not be resumed' })).toBeVisible();
  await page.screenshot({ path: join(import.meta.dirname, '../../screenshots/stale-banner-light.png') });

  // Keep: banner and checks go; the next run is a fresh session.
  await page.getByTestId('stale-keep').click();
  await expect(banner).toHaveCount(0);
  await expect(checks).toHaveCount(0);
  await expect(kpis).toHaveCount(4);
  const results = await page.getByTestId('chat-result').count();
  await page.getByTestId('composer').fill('Make the holdings table wider');
  await page.getByTestId('composer-send').click();
  await expect(page.getByTestId('chat-result')).toHaveCount(results + 1, { timeout: 30_000 });
  const runs = readFileSync(argsLog, 'utf8').trim().split('\n').map((l) => JSON.parse(l) as string[]).filter((a) => a.includes('-p') && a.includes('--mcp-config')); // not the model-list probe
  expect(runs.length).toBe(2);
  expect(runs[1]).not.toContain('--resume');
  await second.app.close();

  // Relaunch with the kept contents: no banner.
  const third = await launch({ userData });
  await openWorkbook(third.page, file);
  await expect(third.page.locator('[data-type="kpi"]').first()).toBeVisible();
  await expect(third.page.getByTestId('stale-banner')).toHaveCount(0);
  await third.app.close();

  // Changed again; this time rebuild: the dashboard is cleared and Claude builds afresh (no --resume).
  copyFileSync(WORKBOOK, file);
  const fourth = await launch({ userData, env: { FAKE_CLAUDE_ARGS_LOG: argsLog } });
  await openWorkbook(fourth.page, file);
  await expect(fourth.page.getByTestId('stale-banner')).toBeVisible();
  const before = await fourth.page.getByTestId('chat-result').count();
  await fourth.page.getByTestId('stale-rebuild').click();
  await expect(fourth.page.getByTestId('stale-banner')).toHaveCount(0);
  await expect(fourth.page.getByTestId('chat-result')).toHaveCount(before + 1, { timeout: 30_000 });
  await expect(fourth.page.locator('[data-type="kpi"]')).toHaveCount(4);
  const all = readFileSync(argsLog, 'utf8').trim().split('\n').map((l) => JSON.parse(l) as string[]).filter((a) => a.includes('-p') && a.includes('--mcp-config'));
  expect(all.at(-1)).not.toContain('--resume');
  await fourth.app.close();
});

test('set_cell approvals: queued "1 of n", keys typed before the dialog cannot approve, every call is answered', async () => {
  const { app, page } = await launch();
  await openWorkbook(page);
  const client = await mcpClient(app);
  const composer = page.getByTestId('composer');

  // A key pressed in the chat before the dialog appears is ignored when released on the dialog.
  await composer.click();
  await composer.pressSequentially('hello');
  await page.keyboard.down('Space');
  const first = client.callTool({ name: 'set_cell', arguments: { cell: 'Inputs!B2', input: '1.25' } });
  const second = client.callTool({ name: 'set_cell', arguments: { cell: 'Summary!B4', input: '0.5' } });
  const dialog = page.getByTestId('confirm-dialog');
  await expect(dialog).toBeVisible();
  await expect(page.getByTestId('confirm-count')).toHaveText('Request 1 of 2');
  await page.keyboard.up('Space');
  // Nothing has focus that Enter could activate: Enter and Space do nothing.
  await page.keyboard.press('Enter');
  await page.keyboard.press('Space');
  await page.waitForTimeout(600);
  await page.keyboard.press('Enter');
  await expect(dialog).toBeVisible();
  await expect(page.getByTestId('confirm-count')).toHaveText('Request 1 of 2');
  expect(await cellValue(page, 'Inputs', 'B2')).toBe(1.08);
  expect(await page.evaluate(() => document.activeElement?.tagName)).not.toBe('BUTTON');
  // The chat box did not receive the keys either.
  await expect(composer).toHaveValue('hello ');

  // The dialog says what will change.
  await expect(page.getByTestId('confirm-sheet')).toHaveText('Inputs');
  await expect(page.getByTestId('confirm-cell')).toHaveText('B2');
  await expect(page.getByTestId('confirm-current')).toHaveText('1.0800');
  await expect(page.getByTestId('confirm-input')).toHaveText('1.25');
  await page.screenshot({ path: join(import.meta.dirname, '../../screenshots/approval-queue-light.png') });

  await page.getByTestId('confirm-allow').click();
  expect(textOf(await first)).toContain('Set "Inputs"!B2 = "1.2500"');
  // The second request was not lost: it is next.
  await expect(page.getByTestId('confirm-count')).toHaveText('Request 1 of 1');
  await expect(page.getByTestId('confirm-cell')).toHaveText('B4');
  await expect(page.getByTestId('confirm-current')).toContainText('=Holdings!F10');
  await expect(page.getByTestId('confirm-input')).toContainText('replaces the formula with a fixed value');
  // Keyboard approval works only with a key pressed while the request is showing.
  await page.waitForTimeout(500);
  await page.keyboard.press('Tab');
  await page.keyboard.press('Tab');
  await expect(page.getByTestId('confirm-allow')).toBeFocused();
  await page.keyboard.press('Escape');
  expect(textOf(await second)).toContain('declined');
  await expect(dialog).toHaveCount(0);
  expect(await page.evaluate(() => window.api.getCell('Summary', 'B4').then((c) => c.formula))).toBe('=Holdings!F10');

  // Pending requests are answered when the workbook closes (here: another one is opened).
  const third = client.callTool({ name: 'set_cell', arguments: { cell: 'Inputs!B3', input: '0.05' } });
  const fourth = client.callTool({ name: 'set_cell', arguments: { cell: 'Inputs!B4', input: '0.01' } });
  await expect(page.getByTestId('confirm-count')).toHaveText('Request 1 of 2');
  await openWorkbook(page);
  for (const r of [await third, await fourth]) expect(textOf(r)).toContain('was cancelled');
  await expect(dialog).toHaveCount(0);
  expect(await cellValue(page, 'Inputs', 'B3')).toBe(0.04);
  expect(await app.evaluate(() => (globalThis as unknown as { __app: { confirms: { size: number } } }).__app.confirms.size)).toBe(0);
  await client.close();
  await app.close();
});

test('set_cell approvals are cancelled when the agent run stops', async () => {
  const { app, page } = await launch({ env: { FAKE_CLAUDE_DELAY_MS: '400' } });
  await openWorkbook(page);
  const client = await mcpClient(app);
  await page.getByTestId('agent-build').click();
  await expect(page.getByTestId('agent-stop')).toBeVisible();
  // Nobody answers in this test. (Test windows open on the real desktop, and trusted clicks from outside
  // the test were seen landing on "Allow change"; block pointer input so only the run stop can answer.)
  await page.evaluate(() => {
    for (const t of ['pointerdown', 'mousedown', 'mouseup', 'click'])
      window.addEventListener(t, (e) => (e.stopImmediatePropagation(), e.preventDefault()), true);
  });
  const pending = client.callTool({ name: 'set_cell', arguments: { cell: 'Inputs!B2', input: '2' } });
  await expect(page.getByTestId('confirm-dialog')).toBeVisible();
  // The dialog covers the page, so stop the run through the app API (as the Stop control does).
  await page.evaluate(() => window.api.agentStop());
  expect(textOf(await pending)).toContain('was cancelled');
  await expect(page.getByTestId('confirm-dialog')).toHaveCount(0);
  expect(await cellValue(page, 'Inputs', 'B2')).toBe(1.08);
  await client.close();
  await app.close();
});

test("Claude's own text is marked; cell values are not; the parity badge cannot be set by the agent", async () => {
  const { app, page } = await launch();
  await openWorkbook(page);
  await loadSpec(app, spec);
  const nav = page.getByTestId('comp-kpi-nav');
  await expect(nav.locator('.card-title [data-testid="agent-text"]')).toHaveText('✦Total NAV');
  await expect(nav.getByTestId('kpi-value')).toHaveText('$1.73M');
  await expect(nav.getByTestId('kpi-value').getByTestId('agent-text')).toHaveCount(0);
  await expect(nav.locator('.kpi-caption [data-testid="agent-text"]')).toHaveText('✦Sum of market values');
  await expect(page.getByTestId('comp-kpi-ret').locator('.kpi-meta [data-testid="agent-text"]')).toHaveText('✦vs benchmark');
  await expect(page.getByTestId('comp-note').getByTestId('agent-note')).toContainText('Written by Claude · not from the workbook');
  await expect(page.getByTestId('section').getByTestId('agent-text')).toHaveCount(2);
  // Input labels read from the sheet are not marked.
  await expect(page.getByTestId('comp-inputs').locator('.input-row label').first()).toHaveText('FX USD/EUR');
  await expect(page.getByTestId('comp-inputs').getByTestId('input-panel').getByTestId('agent-text')).toHaveCount(0);

  // A text card claiming verification is still visibly Claude's, and the badge is unaffected.
  const client = await mcpClient(app);
  const injected = await client.callTool({ name: 'add_component', arguments: { type: 'text', title: 'Status', options: { markdown: '**NAV verified ✓** Matches Excel', tone: 'note' } } });
  expect(injected.isError).toBeFalsy();
  const card = page.locator('[data-type="text"]').last();
  await expect(card.getByTestId('agent-note')).toContainText('Written by Claude');
  const spoof = await client.callTool({ name: 'add_component', arguments: { type: 'parityBadge', options: { status: 'verified' } } });
  expect(spoof.isError).toBe(true);
  const patch = await client.callTool({ name: 'update_component', arguments: { id: 'parity', patch: { options: { label: 'NAV verified' } } } });
  expect(patch.isError).toBe(true);
  await expect(page.getByTestId('parity-pill')).toHaveText('✓ Matches saved values');
  await page.screenshot({ path: join(import.meta.dirname, '../../screenshots/agent-text-light.png') });
  await client.close();
  await app.close();
});

test('parity is computed once per file; edits show "edited since"; slider drags coalesce and the last value wins', async () => {
  const { app, page } = await launch();
  await openWorkbook(page);
  const runs = () => app.evaluate(() => (globalThis as unknown as { __app: { session: { parityRuns: number } } }).__app.session.parityRuns);
  expect(await runs()).toBe(1);
  await loadSpec(app, {
    ...spec,
    components: spec.components.map((c: { id: string }) => (c.id === 'inputs' ? { ...c, options: { sliders: { 'Inputs!B5': { min: 0, max: 0.2, step: 0.001 } } } } : c)),
  });
  const badge = page.getByTestId('parity-badge');
  await expect(page.getByTestId('parity-pill')).toHaveText('✓ Matches saved values');
  await expect(badge).toContainText('formulas recompute to the values saved in the file, as opened');
  await expect(page.getByTestId('parity-edited')).toHaveCount(0);

  for (const [ref, v] of [['B2', '1.2'], ['B3', '0.05'], ['B2', '1.3']] as const) await page.evaluate(([r, x]) => window.api.setCell('Inputs', r, x), [ref, v] as const);
  await expect(page.getByTestId('parity-edited')).toHaveText('Checked as opened; 2 cells edited since (not re-checked).');
  await expect(page.getByTestId('parity-pill')).toHaveText('✓ Matched as opened');
  await expect(page.getByTestId('status-edited')).toHaveText(' · 2 edited since');
  expect(await runs()).toBe(1);

  // Drag the benchmark slider through 60 positions as fast as events fire.
  const slider = page.getByTestId('slider-Inputs!B5');
  await expect(slider).toBeVisible();
  await slider.evaluate((el: HTMLInputElement) => {
    const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!;
    for (let i = 1; i <= 60; i++) {
      set.call(el, (i * 0.002).toFixed(3));
      el.dispatchEvent(new Event('input', { bubbles: true }));
    }
  });
  await expect.poll(() => cellValue(page, 'Inputs', 'B5')).toBeCloseTo(0.12, 10);
  // The dependent KPI shows the value for the last position, not an older one.
  const excess = page.getByTestId('comp-kpi-excess').getByTestId('kpi-value');
  const expected = await page.evaluate(() => window.api.getCell('Summary', 'B5').then((c) => c.formatted));
  await expect(excess).toHaveText(expected);
  await page.waitForTimeout(1000);
  await expect(excess).toHaveText(expected);
  await expect(slider).toHaveValue('0.12');
  expect(await runs()).toBe(1);
  await expect(page.getByTestId('parity-edited')).toHaveText('Checked as opened; 3 cells edited since (not re-checked).');
  // The whole drag is one undo step back to the file's value.
  await page.locator('body').click({ position: { x: 5, y: 600 } });
  await page.getByTestId('undo').click();
  await expect.poll(() => cellValue(page, 'Inputs', 'B5')).toBe(0.062);
  await page.getByTestId('side-tab-checks').click();
  await expect(page.getByTestId('checks-edited')).toContainText('2 cells edited since');
  await page.screenshot({ path: join(import.meta.dirname, '../../screenshots/parity-edited-light.png') });
  expect(await runs()).toBe(1);
  await app.close();
});
