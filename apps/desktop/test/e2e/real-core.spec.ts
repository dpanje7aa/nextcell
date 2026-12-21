import { test, expect } from '@playwright/test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { FIXTURES, launch, loadSpec, openWorkbook } from './helpers';

const spec = JSON.parse(readFileSync(join(FIXTURES, 'all-components.json'), 'utf8'));

test('real calc core: opens Portfolio.xlsx in the app, renders the spec, recalculates edits', async () => {
  const { app, page } = await launch({ env: { CALC_CORE: 'real' } });
  await openWorkbook(page);
  await expect(page.getByTestId('core-kind')).toHaveText('real');
  // Sheet view shows the same values the real core returns.
  await page.getByTestId('tab-sheet-Holdings').click();
  const grid = page.getByTestId('sheet-tab-grid');
  const cells = await page.evaluate(() => window.api.getCells('Holdings', 'A1:F10'));
  for (const r of [0, 1, 9])
    for (let c = 0; c < 6; c++) await expect(grid.locator(`.ag-row[row-id="${r}"] [col-id="${String.fromCharCode(65 + c)}"]`)).toHaveText(cells[r][c].formatted);
  await page.getByTestId('tab-dashboard').click();
  await loadSpec(app, spec);
  for (const type of ['kpi', 'table', 'chart', 'inputPanel', 'sheetView', 'text', 'parityBadge', 'section'])
    await expect(page.locator(`[data-type="${type}"]`).first()).toBeVisible();
  await expect(page.locator('.card-error')).toHaveCount(0);
  // Regression (Holdings Weight/Return once rendered as "$0"): each column shows its own
  // number format from the core, percentages included, in the dashboard table.
  const table = page.locator('[data-type="table"]').getByTestId('table-grid');
  const holdings = await page.evaluate(() => window.api.getCells('Holdings', 'A2:F2'));
  expect(holdings[0][4].formatted).toBe('16.1%');
  expect(holdings[0][5].formatted).toBe('18.2%');
  const row = table.locator('.ag-row[row-id="1"]').first();
  for (const [col, text] of [['B', '1,200'], ['C', '231.40'], ['D', '277,680'], ['E', '16.1%'], ['F', '18.2%']])
    await expect(row.locator(`[col-id="${col}"]`)).toHaveText(text);
  await expect(table.locator('[col-id="E"]', { hasText: '$' })).toHaveCount(0);
  const excess = page.getByTestId('comp-kpi-excess').getByTestId('kpi-value');
  const before = await excess.textContent();
  const fee = page.getByTestId('input-Inputs!B5');
  await fee.click();
  await fee.fill('10');
  await fee.press('Enter');
  await expect(excess).not.toHaveText(before!);
  const v = await page.evaluate(() => window.api.getCell('Summary', 'B5'));
  expect(v.value as number).toBeCloseTo(0.158496 - 0.1, 3);
  await excess.click();
  await expect(page.getByTestId('trace-precedents').getByTestId('trace-item')).toHaveCount(2);
  await app.close();
});
