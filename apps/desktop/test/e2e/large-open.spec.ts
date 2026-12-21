/**
 * Opening a large workbook: the values Excel saved appear first, read-only, with the loading step
 * shown; the full workbook then takes over (editable, parity checked). A full load that runs out
 * of memory leaves the saved values on screen, read-only for good.
 *
 * The workbook is a 464,000-formula synthetic model (about 8 MB) generated into a temp folder by
 * calc-core's profiling script: big enough to see the loading state, too big to commit.
 */
import { test, expect } from '@playwright/test';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { launch, ROOT, tempDir } from './helpers';

const CALC_CORE = join(ROOT, '../../packages/calc-core');
let big = '';

test.beforeAll(() => {
  test.setTimeout(180_000);
  big = join(tempDir('nextcell-large-'), 'Big model.xlsx');
  execFileSync(join(CALC_CORE, 'node_modules/.bin/tsx'), ['scripts/profile-load.ts', '8', '1000', '60', big], { cwd: CALC_CORE, stdio: 'ignore', timeout: 170_000 });
});

test('large workbook: saved values first, read-only while loading, then editable with a parity result', async () => {
  test.setTimeout(180_000);
  const { app, page } = await launch();
  const t0 = Date.now();
  await page.evaluate((p) => void window.api.openPath(p).catch(() => {}), big);

  // The preview: sheets and values on screen, a plain-language step, nothing that needs the engine.
  const banner = page.getByTestId('load-banner');
  await expect(banner).toHaveAttribute('data-state', 'loading', { timeout: 60_000 });
  const firstView = Date.now() - t0;
  await expect(page.getByTestId('load-banner-text')).toContainText(/\(step [1-5] of 5\)/);
  await expect(page.getByTestId('status-parity-verifying')).toBeVisible();
  await expect(page.getByTestId('save-button')).toBeDisabled();
  await expect(page.getByTestId('composer')).toBeDisabled();
  await expect(page.getByTestId('composer-readonly')).toBeVisible();
  await page.getByTestId('tab-sheet-Model2').click();
  const grid = page.getByTestId('sheet-tab-grid');
  await expect(grid.locator('.ag-row[row-id="0"] [col-id="A"]')).toHaveText('Line 1');
  await grid.locator('.ag-row[row-id="0"] [col-id="C"]').click();
  // Formulas can be read, not edited.
  await expect(page.getByTestId('formula-editor')).toHaveText('=Model1!C1+B1');
  await expect(page.getByTestId('formula-editor')).toHaveAttribute('aria-readonly', 'true');
  await expect(page.getByTestId('formula-readonly')).toBeVisible();
  const err = await page.evaluate(() => window.api.setCell('Model1', 'B1', '1').then(() => null, (e: Error) => e.message));
  expect(err).toMatch(/still loading/);
  await page.screenshot({ path: join(ROOT, 'test-results/large-open-loading.png') });

  // The full workbook takes over: same view, editable, verified.
  await expect(banner).toHaveCount(0, { timeout: 120_000 });
  const editable = Date.now() - t0;
  await expect(page.getByTestId('status-parity')).toContainText('464,000/464,000');
  await expect(page.getByTestId('formula-readonly')).toHaveCount(0);
  await expect(page.getByTestId('composer')).toBeEnabled();
  await expect(page.getByTestId('tab-sheet-Model2')).toHaveClass(/active/);
  await expect(page.getByTestId('formula-editor')).toHaveAttribute('aria-readonly', 'false');
  await expect(grid.locator('.ag-row[row-id="0"] [col-id="A"]')).toHaveText('Line 1');
  const before = await page.evaluate(() => window.api.getCell('Model2', 'C1'));
  await page.evaluate(() => window.api.setCell('Model1', 'B1', '1000'));
  const after = await page.evaluate(() => window.api.getCell('Model2', 'C1'));
  expect(after.value).not.toBe(before.value);
  await page.screenshot({ path: join(ROOT, 'test-results/large-open-loaded.png') });
  console.log(`[large-open] 464k formulas: first view ${firstView} ms, editable ${editable} ms`);
  await app.close();
});

test('large workbook: a full load that runs out of memory keeps the saved values, read-only', async () => {
  test.setTimeout(180_000);
  // Only the full load gets the small heap; the preview keeps the normal one.
  const { app, page } = await launch({ env: { NEXTCELL_LOAD_HEAP_MB: '160' } });
  await page.evaluate((p) => void window.api.openPath(p).catch(() => {}), big);
  const banner = page.getByTestId('load-banner');
  await expect(banner).toHaveAttribute('data-state', 'too-large', { timeout: 120_000 });
  await expect(page.getByTestId('load-banner-text')).toHaveText(/^This workbook is too large to recalculate in NextCell \(about [\d,.]+( million)? cells\)\. You are seeing the values Excel saved; editing and the assistant are unavailable\.$/);
  await page.getByTestId('tab-sheet-Model1').click();
  await expect(page.getByTestId('sheet-tab-grid').locator('.ag-row[row-id="0"] [col-id="B"]')).not.toHaveText('');
  await expect(page.getByTestId('composer')).toBeDisabled();
  await expect(page.getByTestId('save-button')).toBeDisabled();
  expect(await page.evaluate(() => window.api.setCell('Model1', 'B1', '1').then(() => null, (e: Error) => e.message))).toMatch(/too large/);
  await page.screenshot({ path: join(ROOT, 'test-results/large-open-too-large.png') });
  await app.close();
});
