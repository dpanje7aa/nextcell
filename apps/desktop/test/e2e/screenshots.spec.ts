import { test, expect } from '@playwright/test';
import { join } from 'node:path';
import { launch, openWorkbook, ROOT } from './helpers';

const OUT = join(ROOT, 'screenshots');

test('screenshots: agent-built dashboard (fake agent replay), light and dark', async () => {
  const { app, page } = await launch({ env: { AGENT_AUTOSTART: '1' } });
  await openWorkbook(page);
  await expect(page.getByTestId('chat-result')).toBeVisible({ timeout: 30_000 });
  await page.waitForTimeout(800);
  for (const theme of ['light', 'dark'] as const) {
    if ((await page.evaluate(() => document.documentElement.dataset.theme)) !== theme) await page.getByTestId('theme-toggle').click();
    await expect(page.locator('html')).toHaveAttribute('data-theme', theme);
    await page.waitForTimeout(600);
    await page.screenshot({ path: join(OUT, `dashboard-${theme}.png`) });
  }
  // Formula editing view: select a formula cell with refs, on the Summary sheet.
  await page.getByTestId('comp-kpi-2').getByTestId('kpi-value').click();
  await page.getByTestId('tab-sheet-Summary').click();
  await page.getByTestId('sheet-tab-grid').locator('.ag-row[row-id="4"] [col-id="B"]').click();
  await page.getByTestId('side-tab-trace').click();
  await page.waitForTimeout(400);
  await page.screenshot({ path: join(OUT, 'formula-trace-dark.png') });
  await app.close();
});

test('screenshots: replay of the live run (recorded shapes), light and dark, full canvas', async () => {
  const { app, page } = await launch({ env: { AGENT_AUTOSTART: '1', FAKE_CLAUDE_RECORDING: join(ROOT, 'test/fixtures/recorded-live.ndjson'), FAKE_CLAUDE_DELAY_MS: '1' } });
  await openWorkbook(page);
  await expect(page.getByTestId('chat-result')).toBeVisible({ timeout: 60_000 });
  await page.waitForTimeout(800);
  for (const theme of ['light', 'dark'] as const) {
    if ((await page.evaluate(() => document.documentElement.dataset.theme)) !== theme) await page.getByTestId('theme-toggle').click();
    await expect(page.locator('html')).toHaveAttribute('data-theme', theme);
    await page.waitForTimeout(600);
    await page.getByTestId('canvas').evaluate((e) => e.scrollTo(0, 0));
    await page.screenshot({ path: join(OUT, `replay-live-${theme}-top.png`) });
    await page.getByTestId('canvas').evaluate((e) => e.scrollTo(0, e.scrollHeight));
    await page.waitForTimeout(400);
    await page.screenshot({ path: join(OUT, `replay-live-${theme}-bottom.png`) });
  }
  await app.close();
});

test('screenshots: live Damodaran run replayed against the real core (17 sheets), light and dark', async () => {
  test.setTimeout(120_000);
  const ginzu = join(ROOT, '../../fixtures/external/damodaran/fcffsimpleginzu.xlsx');
  const { app, page } = await launch({
    env: { CALC_CORE: 'real', AGENT_AUTOSTART: '1', FAKE_CLAUDE_RECORDING: join(ROOT, 'test/fixtures/recorded-live-real-fcffsimpleginzu.ndjson'), FAKE_CLAUDE_DELAY_MS: '1' },
  });
  await openWorkbook(page, ginzu);
  await expect(page.getByTestId('chat-result')).toBeVisible({ timeout: 60_000 });
  await expect(page.locator('.card-error')).toHaveCount(0);
  // The window never grows past its own width, however many sheets there are.
  const overflow = await page.evaluate(() => document.documentElement.scrollWidth - window.innerWidth);
  expect(overflow).toBeLessThanOrEqual(0);
  await expect(page.getByTestId('side-tab-checks')).toBeInViewport();
  await page.waitForTimeout(800);
  for (const theme of ['light', 'dark'] as const) {
    if ((await page.evaluate(() => document.documentElement.dataset.theme)) !== theme) await page.getByTestId('theme-toggle').click();
    await expect(page.locator('html')).toHaveAttribute('data-theme', theme);
    await page.waitForTimeout(600);
    await page.getByTestId('canvas').evaluate((e) => e.scrollTo(0, 0));
    await page.waitForTimeout(300);
    await page.screenshot({ path: join(OUT, `damodaran-${theme}-top.png`) });
    await page.getByTestId('canvas').evaluate((e) => e.scrollTo(0, e.scrollHeight));
    await page.waitForTimeout(400);
    await page.screenshot({ path: join(OUT, `damodaran-${theme}-bottom.png`) });
  }
  await app.close();
});
