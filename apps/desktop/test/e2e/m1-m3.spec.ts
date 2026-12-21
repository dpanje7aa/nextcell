import { test, expect } from '@playwright/test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { FIXTURES, launch, loadSpec, openWorkbook } from './helpers';

const spec = JSON.parse(readFileSync(join(FIXTURES, 'all-components.json'), 'utf8'));

test('M1: window launches', async () => {
  const { app, page } = await launch();
  expect(await page.title()).toBe('NextCell');
  await expect(page.getByTestId('dropzone')).toBeVisible();
  const sandboxed = await page.evaluate(() => typeof (globalThis as { require?: unknown }).require === 'undefined' && typeof window.api === 'object');
  expect(sandboxed).toBe(true);
  await app.close();
});

test('M2: opening an xlsx shows the same values in sheetView as the core API', async () => {
  const { app, page } = await launch();
  await openWorkbook(page);
  await expect(page.getByTestId('core-kind')).toHaveText('real');
  await expect(page.getByTestId('test-data-banner')).toHaveCount(0);
  await page.getByTestId('tab-sheet-Holdings').click();
  const grid = page.getByTestId('sheet-tab-grid');
  await expect(grid.locator('.ag-row').first()).toBeVisible();
  const expected = await page.evaluate(async () => {
    const b = await window.api.resolve('Holdings');
    return { range: b!.range, cells: await window.api.getCells('Holdings', b!.range) };
  });
  expect(expected.range).toBe('A1:F10');
  // Compare every rendered cell with the core's formatted value.
  for (let r = 0; r < expected.cells.length; r++) {
    const row = grid.locator(`.ag-row[row-id="${r}"]`);
    for (let c = 0; c < expected.cells[r].length; c++) {
      const cell = expected.cells[r][c];
      const col = String.fromCharCode(65 + c);
      await expect(row.locator(`[col-id="${col}"]`)).toHaveText(cell.formatted);
    }
  }
  await app.close();
});

test('M3: fixture spec renders all eight component types; drag/resize persists across relaunch', async () => {
  const first = await launch();
  await openWorkbook(first.page);
  await loadSpec(first.app, spec);
  const page = first.page;
  for (const type of ['kpi', 'table', 'chart', 'inputPanel', 'sheetView', 'text', 'parityBadge', 'section'])
    await expect(page.locator(`[data-type="${type}"]`).first()).toBeVisible();
  await expect(page.getByTestId('comp-kpi-nav').getByTestId('kpi-value')).toHaveText(/^\$/);
  await expect(page.getByTestId('chart').locator('canvas').first()).toBeVisible();
  // Computed by the app from its parity check of the file (all formulas in this fixture match).
  await expect(page.getByTestId('parity-pill')).toHaveText('✓ Matches saved values');

  // Drag the "Excess return" KPI header one card to the right... onto the parity slot row below.
  const card = page.getByTestId('comp-kpi-excess');
  const head = card.locator('.card-head');
  const box = (await head.boundingBox())!;
  await page.mouse.move(box.x + 30, box.y + box.height / 2);
  await page.mouse.down();
  await page.mouse.move(box.x + 60, box.y + 200, { steps: 8 });
  await page.mouse.move(box.x + 30, box.y + 1200, { steps: 12 });
  await page.mouse.up();
  // Resize the holdings table from its south-east handle.
  const tbl = page.getByTestId('comp-tbl-holdings').locator('..');
  const handle = tbl.locator('.react-resizable-handle-se');
  await tbl.hover();
  const hb = (await handle.boundingBox())!;
  await page.mouse.move(hb.x + hb.width / 2, hb.y + hb.height / 2);
  await page.mouse.down();
  await page.mouse.move(hb.x + hb.width / 2 + 5, hb.y + 100, { steps: 10 });
  await page.mouse.up();

  const layoutBefore = await page.evaluate(async () => (await window.api.getState()).spec!.layout);
  const excess = layoutBefore.find((l) => l.id === 'kpi-excess')!;
  const holdings = layoutBefore.find((l) => l.id === 'tbl-holdings')!;
  expect(excess.y).toBeGreaterThan(1);
  expect(holdings.h).toBeGreaterThan(8);
  await first.app.close();

  const second = await launch({ userData: first.userData });
  await openWorkbook(second.page);
  const layoutAfter = await second.page.evaluate(async () => (await window.api.getState()).spec!.layout);
  expect(layoutAfter).toEqual(layoutBefore);
  await expect(second.page.locator('[data-type="kpi"]')).toHaveCount(3);
  await second.app.close();
});
