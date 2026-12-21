import { test, expect } from '@playwright/test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { launch, openWorkbook, tempDir } from './helpers';

test('M8: CLI missing shows a clear message', async () => {
  const { app, page } = await launch({ env: { CLAUDE_BIN: '/nonexistent/bin/claude' } });
  await openWorkbook(page);
  await page.getByTestId('agent-build').click();
  const banner = page.getByTestId('agent-error');
  await expect(banner).toHaveAttribute('data-code', 'cli-missing');
  await expect(banner).toContainText('Claude Code not found');
  await expect(banner).toContainText('Install it');
  await expect(page.getByTestId('agent-state')).toHaveText(/error/);
  await app.close();
});

test('M8: logged out shows a clear message', async () => {
  const { app, page } = await launch({ env: { FAKE_CLAUDE_MODE: 'logged-out' } });
  await openWorkbook(page);
  await page.getByTestId('agent-build').click();
  const banner = page.getByTestId('agent-error');
  await expect(banner).toHaveAttribute('data-code', 'logged-out');
  await expect(banner).toContainText('Sign in to Claude Code');
  await expect(banner).toContainText('/login');
  await app.close();
});

test('M8: rate limited shows a clear message once', async () => {
  const { app, page } = await launch({ env: { FAKE_CLAUDE_MODE: 'rate-limit' } });
  await openWorkbook(page);
  await page.getByTestId('agent-build').click();
  const banner = page.getByTestId('agent-error');
  await expect(banner).toHaveAttribute('data-code', 'rate-limited');
  await expect(banner).toContainText('Usage limit reached');
  await expect(banner).toContainText('resets at');
  await page.waitForTimeout(500);
  await expect(banner).toHaveCount(1);
  await app.close();
});

test('M8: crash shows the exit code', async () => {
  const { app, page } = await launch({ env: { FAKE_CLAUDE_MODE: 'crash' } });
  await openWorkbook(page);
  await page.getByTestId('agent-build').click();
  await expect(page.getByTestId('agent-error')).toHaveAttribute('data-code', 'crashed');
  await expect(page.getByTestId('agent-error')).toContainText('code 3');
  await app.close();
});

test('M8: resume continues the stored session after relaunch', async () => {
  const userData = tempDir();
  const argsLog = join(tempDir('args-'), 'args.jsonl');
  const env = { FAKE_CLAUDE_ARGS_LOG: argsLog };
  const first = await launch({ userData, env: { ...env, AGENT_AUTOSTART: '1' } });
  await openWorkbook(first.page);
  await expect(first.page.getByTestId('chat-result')).toBeVisible({ timeout: 30_000 });
  await first.app.close();

  const second = await launch({ userData, env });
  await openWorkbook(second.page);
  const page = second.page;
  // Chat history and dashboard survive the relaunch.
  await expect(page.getByTestId('chat-report')).toContainText('XIRR');
  await expect(page.locator('[data-type="kpi"]')).toHaveCount(4);
  await expect(page.getByText('Continues the saved session')).toBeVisible();
  await page.getByTestId('composer').fill('Make the holdings table wider');
  await page.getByTestId('composer-send').click();
  await expect(page.getByTestId('chat-assistant').last()).toContainText('Resumed session. You said: Make the holdings table wider');
  const runs = readFileSync(argsLog, 'utf8').trim().split('\n').map((l) => JSON.parse(l) as string[]).filter((a) => a.includes('-p') && a.includes('--mcp-config')); // not the model-list probe
  expect(runs).toHaveLength(2);
  expect(runs[0]).not.toContain('--resume');
  expect(runs[1][runs[1].indexOf('--resume') + 1]).toBe('fake-session-0001');
  await second.app.close();
});
