/**
 * Agent choice (ACP), model/effort/skills controls and highlight-to-agent,
 * driven by the fake ACP agent (test/fixtures/fake-acp-agent.mjs). No real
 * agent is contacted: Claude Code is the fake CLI from helpers.ts.
 */
import { expect, test, type Page } from '@playwright/test';
import { chmodSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import electronPath from 'electron';
import { FIXTURES, ROOT, launch, loadSpec, openWorkbook, tempDir } from './helpers';

const OUT = join(ROOT, 'screenshots');
const SPEC = JSON.parse(readFileSync(join(FIXTURES, 'all-components.json'), 'utf8'));

/** A launcher for the fake ACP agent that sets its log file (no Keychain needed in tests). */
function fakeAgentLauncher(dir: string, log: string): string {
  const p = join(dir, 'fake-acp');
  writeFileSync(p, `#!/bin/sh\nexport FAKE_ACP_LOG='${log}'\nELECTRON_RUN_AS_NODE=1 exec '${electronPath as unknown as string}' '${join(FIXTURES, 'fake-acp-agent.mjs')}' "$@"\n`);
  chmodSync(p, 0o755);
  return p;
}

const gridCell = (page: Page, row1: number, col: string) => page.getByTestId('sheet-tab-grid').locator(`.ag-row[row-id="${row1 - 1}"] [col-id="${col}"]`).first();

async function shot(page: Page, name: string, clip?: 'side'): Promise<void> {
  mkdirSync(OUT, { recursive: true });
  if (clip === 'side') {
    const box = (await page.locator('.side').boundingBox())!;
    await page.screenshot({ path: join(OUT, name), clip: { x: box.x - 1, y: box.y, width: box.width + 1, height: box.height } });
  } else await page.screenshot({ path: join(OUT, name) });
}

test('agents: Claude Code by default, model/effort/skills controls, settings lists detected and registry agents', async () => {
  const { app, page } = await launch({ env: { AGENT_REGISTRY_OFFLINE: '1', AGENT_SKILLS_HOME: tempDir('home-') } });
  try {
    await page.setViewportSize({ width: 1440, height: 900 });
    await openWorkbook(page);
    await loadSpec(app, SPEC);
    await expect(page.getByTestId('agent-picker')).toHaveValue('claude-code');
    await expect(page.getByTestId('safety-badge')).toHaveAttribute('data-locked', '1');
    await expect(page.getByTestId('safety-badge')).toContainText('Workbook tools only');
    // Models come from the CLI (fake-claude answers the initialize control request).
    const models = await page.getByTestId('model-picker').locator('option').allTextContents();
    expect(models).toEqual(expect.arrayContaining(['Default (recommended)', 'Sonnet 5.5', 'Haiku 5.5']));
    await page.getByTestId('model-picker').selectOption('sonnet');
    await page.getByTestId('effort-picker').selectOption('high');
    await page.getByTestId('skills-button').click();
    await expect(page.getByTestId('skill-row')).toHaveCount(3);
    await page.locator('[data-skill="nextcell:audit-model"] input').check();
    await expect(page.getByTestId('skills-button')).toContainText('1');
    const saved = await page.evaluate(() => window.api.agentRunSettings());
    expect(saved.workbook).toMatchObject({ model: 'sonnet', effort: 'high', skills: ['nextcell:audit-model'] });
    await shot(page, 'agent-controls-claude.png', 'side');
    await page.keyboard.press('Escape');
    await page.mouse.click(10, 500);

    await page.getByTestId('agents-settings').click();
    const dlg = page.getByTestId('agents-settings-dialog');
    await expect(dlg.locator('[data-agent="claude-code"]')).toBeVisible();
    await expect(dlg.getByTestId('registry-agent').first()).toBeVisible();
    expect(await dlg.getByTestId('registry-agent').count()).toBeGreaterThan(20);
    await shot(page, 'agents-settings.png');
    await dlg.getByTestId('agents-close').click();
  } finally {
    await app.close();
  }
});

test('highlight-to-agent with an ACP agent: two components and a range reach the agent, its references link back', async () => {
  const dir = tempDir('acp-e2e-');
  const log = join(dir, 'acp.log');
  const launcher = fakeAgentLauncher(dir, log);
  const { app, page } = await launch({ env: { AGENT_REGISTRY_OFFLINE: '1', AGENT_SKILLS_HOME: tempDir('home-') } });
  try {
    await page.setViewportSize({ width: 1440, height: 900 });
    await openWorkbook(page);
    await loadSpec(app, SPEC);
    await page.evaluate((cmd) => window.api.agentSaveCustom({ name: 'Fake ACP', command: cmd, args: ['--acp'], envNames: [] }), launcher);
    const custom = (await page.evaluate(() => window.api.agentCatalog())).agents.find((a) => a.name === 'Fake ACP')!;
    expect(custom).toMatchObject({ backend: 'acp', source: 'custom', lockedDown: false });

    // Test connection: handshake + session only.
    const t = await page.evaluate((id) => window.api.agentTest(id), custom.id);
    expect(t).toMatchObject({ ok: true, protocolVersion: 1 });
    const afterTest = readFileSync(log, 'utf8');
    expect(afterTest).toContain('"method":"session/new"');
    expect(afterTest).not.toContain('session/prompt');

    // Choosing it asks once, then the badge says what it can do.
    await page.getByTestId('agent-picker').selectOption(custom.id);
    await expect(page.getByTestId('unlock-dialog')).toBeVisible();
    await page.getByTestId('unlock-ok').click();
    await expect(page.getByTestId('safety-badge')).toHaveAttribute('data-locked', '0');
    await expect(page.getByTestId('safety-badge')).toContainText('This agent can also use its own tools on your Mac');

    // Select two dashboard components (click, Cmd-click) and add them to the chat.
    await page.getByTestId('comp-kpi-nav').click({ position: { x: 40, y: 70 } });
    await page.getByTestId('comp-chart-monthly').click({ position: { x: 40, y: 14 }, modifiers: ['Meta'] });
    await expect(page.locator('[data-picked="1"]')).toHaveCount(2);
    await expect(page.getByTestId('selection-bar')).toBeVisible();
    await shot(page, 'selection-dashboard.png');
    await page.getByTestId('ask-about-this').click();
    await expect(page.getByTestId('context-chip')).toHaveCount(2);

    // Drag a range in a sheet and add it with Cmd+L.
    await page.getByTestId('tab-sheet-Holdings').click();
    await expect(gridCell(page, 2, 'A')).toBeVisible();
    const a = (await gridCell(page, 2, 'A').boundingBox())!;
    const c = (await gridCell(page, 4, 'C').boundingBox())!;
    await page.mouse.move(a.x + a.width / 2, a.y + a.height / 2);
    await page.mouse.down();
    await page.mouse.move(a.x + a.width / 2 + 20, a.y + a.height / 2 + 10, { steps: 3 });
    await page.mouse.move(c.x + c.width / 2, c.y + c.height / 2, { steps: 6 });
    await page.mouse.up();
    await expect(page.getByTestId('selection-bar')).toContainText('Holdings!A2:C4');
    await shot(page, 'selection-range.png');
    // Single-cell selection and the formula bar still work alongside the range.
    await gridCell(page, 3, 'D').click({ modifiers: ['Shift'] });
    await expect(page.getByTestId('selection-bar')).toContainText('Holdings!A2:D3');
    await gridCell(page, 2, 'A').click();
    await expect(page.getByTestId('selection-bar')).toHaveCount(0);
    await expect(page.getByTestId('namebox')).toContainText('Holdings!A2');
    await page.mouse.move(a.x + a.width / 2, a.y + a.height / 2);
    await page.mouse.down();
    await page.mouse.move(c.x + c.width / 2, c.y + c.height / 2, { steps: 6 });
    await page.mouse.up();
    await expect(page.getByTestId('selection-bar')).toContainText('Holdings!A2:C4');
    await page.keyboard.press('Meta+l');
    await expect(page.getByTestId('context-chip')).toHaveCount(3);
    await shot(page, 'selection-chips.png');

    await page.getByTestId('composer').fill('What drives these?');
    await page.getByTestId('composer-send').click();
    // The agent asks for a workbook tool (allow once) and for its own shell (deny is the default).
    await expect(page.getByTestId('permission-dialog')).toHaveAttribute('data-workbook-tool', '1');
    await page.waitForTimeout(450);
    await page.getByTestId('permission-allow_once').click();
    await expect(page.getByTestId('permission-dialog')).toHaveAttribute('data-workbook-tool', '0');
    await expect(page.getByTestId('permission-allow_always')).toHaveCount(0);
    await page.keyboard.press('Escape');
    await expect(page.getByTestId('chat-assistant').last()).toContainText('You selected', { timeout: 20_000 });
    await expect(page.getByTestId('context-chip')).toHaveCount(0);

    // What the agent received: the selection as wrapped data, then the message.
    const lines = readFileSync(log, 'utf8').trim().split('\n').map((l) => JSON.parse(l));
    const prompt = lines.find((l) => l.method === 'session/prompt');
    const text: string = prompt.params.prompt.map((b: { text?: string }) => b.text ?? '').join('\n');
    expect(text).toContain('[The user selected these in the app for this message.');
    expect(text).toMatch(/<workbook_data[^>]*>[\s\S]*Component kpi-nav · kpi[\s\S]*Component chart-monthly · chart[\s\S]*Range "Holdings"!A2:C4 · 3 rows × 3 columns[\s\S]*<\/workbook_data>\n\n\[User message\]\nWhat drives these\?$/);
    expect(lines.find((l) => l.permissionAnswer === 'shell').outcome).toEqual({ outcome: 'selected', optionId: 'reject' });
    expect(lines.find((l) => l.permissionAnswer === 'workbook').outcome).toEqual({ outcome: 'selected', optionId: 'allow' });
    const session = lines.filter((l) => l.sessionCreated && l.method === 'session/new').at(-1);
    expect(session.cwdEntries).toEqual([]);
    expect(session.systemPrompt).toBe(true);
    expect(session.envKeys).not.toContain('APP_USER_DATA');
    // The chat shows the user's message with what was attached, not the context block.
    await expect(page.getByTestId('chat-user').last()).toContainText('What drives these?');
    await expect(page.getByTestId('chat-user').last()).not.toContainText('workbook_data');

    // The agent's references are links: component → dashboard + pulse; range → the sheet.
    const reply = page.getByTestId('chat-assistant').last();
    await expect(reply.locator('[data-ref-component="kpi-nav"]')).toBeVisible();
    await expect(reply.locator('[data-ref-component="chart-monthly"]')).toBeVisible();
    await expect(reply.locator('[data-ref-range="Holdings!A2:C4"]')).toBeVisible();
    // ACP config options appear once the session exists: model and thinking, but not "mode".
    await expect(page.getByTestId('model-picker').locator('option')).toHaveText(['Fake Fast', 'Fake Smart']);
    await expect(page.getByTestId('effort-picker').locator('option')).toHaveText(['Thinking: default', 'Low', 'High']);
    await shot(page, 'agent-controls-acp.png', 'side');
    await reply.locator('[data-ref-component="kpi-nav"]').click();
    await expect(page.getByTestId('tab-dashboard')).toHaveClass(/active/);
    await expect(page.getByTestId('comp-kpi-nav')).toHaveClass(/pulse/);
    await reply.locator('[data-ref-range="Holdings!A2:C4"]').click();
    await expect(page.getByTestId('tab-sheet-Holdings')).toHaveClass(/active/);
    await expect(page.getByTestId('selection-bar')).toContainText('Holdings!A2:C4');
    await expect(page.getByTestId('composer-status')).toContainText('$0.01');
    // Esc clears the selection.
    await page.mouse.click(5, 300);
    await page.keyboard.press('Escape');
    await expect(page.getByTestId('selection-bar')).toHaveCount(0);
    expect(existsSync(log)).toBe(true);
  } finally {
    await app.close();
  }
});
