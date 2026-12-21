/**
 * Real downloaded workbooks through the actual app with the REAL calc core
 * (engine in its child process). No agent involved. Reference numbers come
 * from calc-core itself, loaded directly in this test process.
 */
import { test, expect, type Page } from '@playwright/test';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import type { CalcCore, ParityReport, VbaModule } from '@contract';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js';
import { launch, mcpEndpoint, openWorkbook, ROOT } from './helpers';

const EXT = join(ROOT, '../../fixtures/external');
const GINZU = join(EXT, 'damodaran/fcffsimpleginzu.xlsx');
const TEST_NAMES = join(EXT, 'apache-poi/testNames.xlsm');
const POI_57181 = join(EXT, 'apache-poi/57181.xlsm');
const SHOTS = join(ROOT, 'screenshots');

async function reference(path: string): Promise<{ parity: ParityReport; vba: VbaModule[]; sheets: string[] }> {
  const mod = (await import(pathToFileURL(join(ROOT, '../../packages/calc-core/dist/index.js')).href)) as { createCalcCore(): CalcCore };
  const wb = await mod.createCalcCore().loadWorkbook(path);
  const out = { parity: wb.parityReport(), vba: wb.vbaInventory(), sheets: wb.getSheets().map((s) => s.name) };
  wb.close();
  return out;
}

const n = (x: number) => x.toLocaleString('en-US');

async function expectParityShown(page: Page, p: ParityReport): Promise<void> {
  await expect(page.getByTestId('status-parity')).toHaveText(`Parity as opened ${n(p.counts.match)}/${n(p.totalFormulaCells)}`);
  await page.getByTestId('status-parity').click();
  await expect(page.getByTestId('side-tab-checks')).toHaveClass(/active/);
  await expect(page.getByTestId('checks-parity-match')).toHaveText(n(p.counts.match));
  await expect(page.getByTestId('checks-parity-total')).toHaveText(n(p.totalFormulaCells));
  // Near-matches are inside counts.mismatch in the report and shown as their own count.
  const near = p.nearMatchCount ?? 0;
  for (const [status, count] of Object.entries(p.counts)) await expect(page.getByTestId(`checks-count-${status}`)).toHaveAttribute('data-count', String(status === 'mismatch' ? count - near : count));
  await expect(page.getByTestId('checks-count-near-match')).toHaveAttribute('data-count', String(near));
  if (p.arrayCells) await expect(page.getByTestId('checks-array-cells')).toHaveAttribute('data-count', String(p.arrayCells));
  await expect(page.getByTestId('checks-issue')).toHaveCount(Math.min(p.issues.length, 150));
  if (p.unsupportedFunctions.length) for (const f of p.unsupportedFunctions) await expect(page.getByTestId('checks-unsupported')).toContainText(f);
  else await expect(page.getByTestId('checks-unsupported')).toHaveCount(0);
}

async function expectSheetCells(page: Page, sheet: string, refs: string[]): Promise<void> {
  await page.getByTestId(`tab-sheet-${sheet}`).click();
  const grid = page.getByTestId('sheet-tab-grid');
  await expect(grid).toHaveAttribute('data-sheet', sheet);
  for (const ref of refs) {
    const c = await page.evaluate(([s, r]) => window.api.getCell(s, r), [sheet, ref]);
    const col = ref.replace(/\d+/, '');
    const row = Number(ref.replace(/\D+/, '')) - 1;
    const cell = grid.locator(`.ag-row[row-id="${row}"] [col-id="${col}"]`).first();
    await expect(cell, `${sheet}!${ref}`).toHaveText(c.formatted.trim());
  }
}

test('7a: Damodaran fcffsimpleginzu (17 sheets): opens, sheets render, parity equals calc-core, an input edit recalculates another sheet', async () => {
  test.setTimeout(120_000);
  const ref = await reference(GINZU);
  expect(ref.sheets).toHaveLength(17);
  const { app, page } = await launch({ env: { CALC_CORE: 'real' } });
  const t0 = Date.now();
  await openWorkbook(page, GINZU);
  const openMs = Date.now() - t0;
  await expect(page.getByTestId('core-kind')).toHaveText('real');
  await expect(page.locator('[data-testid^="tab-sheet-"]')).toHaveCount(17);
  for (const s of ref.sheets) await expect(page.getByTestId(`tab-sheet-${s}`)).toBeVisible();

  await expectParityShown(page, ref.parity);
  await page.screenshot({ path: join(SHOTS, 'checks-damodaran-light.png') });

  // Sheet views render the core's values on three different sheets.
  await expectSheetCells(page, 'Input sheet', ['A11', 'B11', 'B12', 'B21', 'B23']);
  await expectSheetCells(page, 'Valuation output', ['A3', 'B3', 'C3', 'B5']);
  await expectSheetCells(page, 'Cost of capital worksheet', ['A3', 'B3']);

  // Edit Revenues on the input sheet through the formula bar.
  const b3Before = await page.evaluate(() => window.api.getCell('Valuation output', 'B3'));
  const vpsBefore = await page.evaluate(() => window.api.getCell('Valuation output', 'B33'));
  await page.getByTestId('tab-sheet-Input sheet').click();
  await page.getByTestId('sheet-tab-grid').locator('.ag-row[row-id="10"] [col-id="B"]').click();
  await expect(page.getByTestId('namebox')).toHaveText('Input sheet!B11');
  const editor = page.getByTestId('formula-editor');
  await expect(editor).toHaveText('21765.4');
  await editor.click();
  await page.keyboard.press('Meta+A');
  await page.keyboard.type('30000');
  await page.keyboard.press('Enter');
  await expect.poll(async () => (await page.evaluate(() => window.api.getCell('Input sheet', 'B11'))).value).toBe(30000);
  const b3After = await page.evaluate(() => window.api.getCell('Valuation output', 'B3'));
  const vpsAfter = await page.evaluate(() => window.api.getCell('Valuation output', 'B33'));
  expect(b3After.value).not.toBe(b3Before.value);
  expect(b3After.value).toBe(30000);
  expect(vpsAfter.value).not.toBe(vpsBefore.value);
  await expectSheetCells(page, 'Valuation output', ['B3']);
  await expect(page.getByTestId('sheet-tab-grid').locator('.ag-row[row-id="2"] [col-id="B"]')).toContainText('30,000');
  console.log(JSON.stringify({ openMs, parity: ref.parity.counts, total: ref.parity.totalFormulaCells, b3: [b3Before.formatted, b3After.formatted], valuePerShare: [vpsBefore.formatted, vpsAfter.formatted] }));
  // Undo restores both.
  await page.locator('body').click({ position: { x: 5, y: 900 } });
  await page.getByTestId('undo').click();
  await expect.poll(async () => (await page.evaluate(() => window.api.getCell('Valuation output', 'B33'))).value).toBe(vpsBefore.value);
  await app.close();
});

test('7b: macro workbook testNames.xlsm: opens, VBA inventory shown with classifications, UDF cells flagged', async () => {
  const ref = await reference(TEST_NAMES);
  const { app, page } = await launch({ env: { CALC_CORE: 'real' } });
  await openWorkbook(page, TEST_NAMES);
  await expect(page.getByTestId('status-vba')).toHaveText(`VBA ${ref.vba.reduce((k, m) => k + m.procedures.length, 0)} procedures`);
  await expectParityShown(page, ref.parity);
  for (const m of ref.vba) {
    if (!m.procedures.length) {
      await expect(page.getByTestId('vba-empty-modules')).toContainText(m.name);
      continue;
    }
    const mod = page.locator(`[data-testid="vba-module"][data-module="${m.name}"]`);
    await expect(mod).toBeVisible();
    for (const p of m.procedures) await expect(mod.locator(`[data-proc="${p.name}"]`)).toHaveAttribute('data-class', p.classification);
  }
  await expect(page.locator('[data-proc="myFunc"]')).toContainText('used in 2 cells');
  await expect(page.locator('[data-proc="Macro1"] .cls')).toHaveText('action');
  await page.screenshot({ path: join(SHOTS, 'checks-vba-light.png') });
  await page.getByTestId('theme-toggle').click();
  await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark');
  await page.waitForTimeout(300);
  await page.screenshot({ path: join(SHOTS, 'checks-vba-dark.png') });
  // A flagged cell jumps to its sheet with its formula.
  const first = ref.parity.issues[0];
  await page.locator(`[data-testid="checks-issue"][data-addr="${first.sheet}!${first.ref}"]`).click();
  await expect(page.getByTestId('namebox')).toHaveText(`${first.sheet}!${first.ref}`);
  console.log(JSON.stringify({ parity: ref.parity.counts, unsupported: ref.parity.unsupportedFunctions, vba: ref.vba.map((m) => [m.name, m.procedures.map((p) => `${p.name}:${p.classification}`)]) }));
  await app.close();
});

test('7b: macro workbook 57181.xlsm (7 sheets, 44 procedures): opens with every procedure classified', async () => {
  const ref = await reference(POI_57181);
  const { app, page } = await launch({ env: { CALC_CORE: 'real' } });
  await openWorkbook(page, POI_57181);
  await expect(page.locator('[data-testid^="tab-sheet-"]')).toHaveCount(ref.sheets.length);
  await expectParityShown(page, ref.parity);
  const procs = ref.vba.flatMap((m) => m.procedures);
  await expect(page.getByTestId('vba-proc')).toHaveCount(procs.length);
  await expect(page.locator('[data-testid="vba-proc"][data-class="action"]')).toHaveCount(procs.filter((p) => p.classification === 'action').length);
  await expectSheetCells(page, ref.sheets[1], ['A1', 'B2']);
  console.log(JSON.stringify({ sheets: ref.sheets.length, procedures: procs.length, parity: ref.parity.counts }));
  await app.close();
});

test('7c prep: agent tool outputs on the 17-sheet Damodaran workbook stay bounded', async () => {
  const { app, page } = await launch({ env: { CALC_CORE: 'real' } });
  await openWorkbook(page, GINZU);
  const { url, token } = await mcpEndpoint(app);
  const client = new Client({ name: 'size-probe', version: '0' });
  await client.connect(new StreamableHTTPClientTransport(new URL(url), { requestInit: { headers: { Authorization: `Bearer ${token}` } } }));
  const calls: [string, Record<string, unknown>][] = [
    ['inspect_workbook', {}],
    ['get_parity_report', {}],
    ['get_vba_inventory', {}],
    ['read_range', { sheet: 'Valuation output', range: 'A1:M40', mode: 'both' }],
    ['read_range', { sheet: 'Input sheet', range: 'A1:C60' }],
    ['find_cells', { query: 'value' }],
    ['trace', { cell: "'Valuation output'!B33", direction: 'precedents', depth: 3 }],
  ];
  const sizes: Record<string, number> = {};
  for (const [name, args] of calls) {
    const res = await client.callTool({ name, arguments: args });
    const text = (res.content as { text: string }[]).map((c) => c.text).join('');
    expect(res.isError, `${name}: ${text.slice(0, 200)}`).toBeFalsy();
    sizes[`${name}${args.sheet ? ` ${args.sheet}!${args.range}` : ''}`] = text.length;
    expect(text.length, name).toBeLessThan(16_000);
  }
  console.log(JSON.stringify(sizes));
  await client.close();
  await app.close();
});
