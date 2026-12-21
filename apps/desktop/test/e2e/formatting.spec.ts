/**
 * Workbook formatting in the sheet views, with the REAL calc core.
 *
 * The Damodaran expectations were read off the file's raw XML (xl/styles.xml,
 * xl/theme/theme1.xml, xl/worksheets/sheet1.xml), not from the style reader:
 *   Input sheet B11  s=195 → fillId 4 = solid FFFFFF00; font 39 (Helv 12, no colour → black)
 *   Input sheet A5   s=502 → fillId 7 = theme 2 = lt2 EEECE1; font 40 bold; merged A5:J5
 *   Input sheet C16  font <i/> colour FFFF0000
 *   Input sheet F7   s=516 → fillId 7 (EEECE1); merged F7:I11
 *   Input sheet D11  s=515 → fillId 4 (FFFF00); merged D11:D15
 * Conditional formats, near-matches and the 50,000-row sheet use SYNTHETIC workbooks
 * written here (the real files' only conditional formats are cellIs rules on sheets
 * that do not change when edited).
 */
import { test, expect, type Locator, type Page } from '@playwright/test';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { launch, loadSpec, openWorkbook, ROOT, tempDir } from './helpers';
import { buildRawXlsx, cell, rows, stylesXml } from '../../../../packages/calc-core/test/helpers/raw-xlsx';

const GINZU = join(ROOT, '../../fixtures/external/damodaran/fcffsimpleginzu.xlsx');
const SHOTS = join(ROOT, 'screenshots');

const YELLOW = 'rgb(255, 255, 0)';
const LT2 = 'rgb(238, 236, 225)';

const gridCell = (page: Page, row1: number, col: string, grid = 'sheet-tab-grid'): Locator => page.getByTestId(grid).locator(`.ag-row[row-id="${row1 - 1}"] [col-id="${col}"]`).first();
const css = (l: Locator, prop: string) => l.evaluate((e, p) => getComputedStyle(e).getPropertyValue(p), prop);

const BASE = `<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf fontId="0" fillId="0" borderId="0"/></cellXfs>`;
const DXF = '<dxfs count="1"><dxf><font><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs>';

function synthetic(name: string, body: string): string {
  const file = join(tempDir('fmt-'), name);
  writeFileSync(file, buildRawXlsx({ styles: stylesXml(BASE + DXF), sheets: [{ name: 'S', body }] }));
  return file;
}

test('formatting 1: Damodaran sheet keeps fills, fonts and merges; light sheet surface in dark mode; theme toggle', async () => {
  test.setTimeout(120_000);
  const { app, page } = await launch();
  await openWorkbook(page, GINZU);
  await page.getByTestId('tab-sheet-Input sheet').click();
  const grid = page.getByTestId('sheet-tab-grid');
  await expect(grid).toHaveAttribute('data-colors', 'workbook');
  const b11 = gridCell(page, 11, 'B');
  await expect(b11).toHaveText('$21,765.40');
  await expect.poll(() => css(b11, 'background-color')).toBe(YELLOW);
  expect(await css(b11, 'color')).toBe('rgb(0, 0, 0)');
  const c16 = gridCell(page, 16, 'C');
  await expect.poll(() => css(c16, 'color')).toBe('rgb(255, 0, 0)');
  expect(await css(c16, 'font-style')).toBe('italic');

  // Merges: one box over exactly the cells they cover, in the anchor's style.
  for (const [ref, bg, first, last] of [['A5:J5', LT2, [5, 'A'], [5, 'J']], ['F7:I11', LT2, [7, 'F'], [11, 'I']], ['D11:D15', YELLOW, [11, 'D'], [15, 'D']]] as const) {
    const box = grid.locator(`[data-testid="merge-overlay"][data-merge="${ref}"]`);
    await expect(box).toHaveCount(1);
    expect(await css(box, 'background-color'), ref).toBe(bg);
    // Columns are virtualised: measure the left/top edges with the first cell in view, the right/bottom with the last.
    const vp = grid.locator('.ag-grid-viewport');
    await vp.evaluate((el) => (el.scrollLeft = 0));
    const a = (await gridCell(page, first[0], first[1]).boundingBox())!;
    let b = (await box.boundingBox())!;
    expect(Math.abs(b.x - a.x), `${ref} left`).toBeLessThanOrEqual(1);
    expect(Math.abs(b.y - a.y), `${ref} top`).toBeLessThanOrEqual(1);
    for (let x = 300; !(await gridCell(page, last[0], last[1]).count()) && x < 20_000; x += 300) {
      await vp.evaluate((el, v) => (el.scrollLeft = v), x);
      await page.waitForTimeout(50);
    }
    const z = (await gridCell(page, last[0], last[1]).boundingBox())!;
    b = (await box.boundingBox())!;
    expect(Math.abs(b.x + b.width - (z.x + z.width)), `${ref} right`).toBeLessThanOrEqual(1);
    expect(Math.abs(b.y + b.height - (z.y + z.height)), `${ref} bottom`).toBeLessThanOrEqual(1);
    await vp.evaluate((el) => (el.scrollLeft = 0));
  }
  await expect(grid.locator('[data-merge="A5:J5"]')).toHaveCSS('font-weight', '700');
  // Clicking inside a merge selects its top-left cell.
  await gridCell(page, 9, 'G').click({ force: true });
  await expect(page.getByTestId('namebox')).toHaveText('Input sheet!F7');
  await grid.locator('.ag-grid-viewport').evaluate((el) => (el.scrollLeft = 0));
  await page.waitForTimeout(150);
  await page.screenshot({ path: join(SHOTS, 'sheet-formatting-damodaran-light.png') });

  // Dark app theme: the chrome goes dark, the sheet keeps its colours on a light surface.
  await page.getByTestId('theme-toggle').click();
  await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark');
  await expect.poll(() => css(b11, 'background-color')).toBe(YELLOW);
  expect(await css(grid.locator('.ag-row[row-id="10"]').first(), 'background-color')).toBe('rgb(255, 255, 255)');
  await page.screenshot({ path: join(SHOTS, 'sheet-formatting-damodaran-dark.png') });

  // "NextCell theme" drops the workbook colours (and is remembered).
  await page.getByTestId('sheet-colors-app').click();
  await expect(grid).toHaveAttribute('data-colors', 'app');
  await expect.poll(() => css(b11, 'background-color')).not.toBe(YELLOW);
  await expect(b11).toHaveText('$21,765.40');
  await page.getByTestId('sheet-colors-workbook').click();
  await expect.poll(() => css(b11, 'background-color')).toBe(YELLOW);
  await page.getByTestId('theme-toggle').click();
  await app.close();
});

test('formatting 2: a conditional format follows an edit (SYNTHETIC)', async () => {
  const file = synthetic(
    'cf.xlsx',
    `<sheetData>${rows([cell('A1', 5), cell('A2', 20), cell('B1', 1), cell('B2', 2), cell('B3', 3)])}</sheetData><conditionalFormatting sqref="A1:A3"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>10</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="B1:B3"><cfRule type="dataBar" priority="2"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>`,
  );
  const { app, page } = await launch();
  await openWorkbook(page, file);
  await page.getByTestId('tab-sheet-S').click();
  const a1 = gridCell(page, 1, 'A');
  const a2 = gridCell(page, 2, 'A');
  await expect.poll(() => css(a2, 'background-color')).toBe('rgb(255, 199, 206)');
  expect(await css(a2, 'color')).toBe('rgb(156, 0, 6)');
  expect(await css(a1, 'background-color')).not.toBe('rgb(255, 199, 206)');
  expect(await css(gridCell(page, 3, 'B'), 'background-image')).toContain('linear-gradient');
  await a1.click();
  const editor = page.getByTestId('formula-editor');
  await editor.click();
  await page.keyboard.press('Meta+A');
  await page.keyboard.type('50');
  await page.keyboard.press('Enter');
  await expect(a1).toHaveText('50');
  await expect.poll(() => css(a1, 'background-color')).toBe('rgb(255, 199, 206)');
  // Undo puts the value and the plain background back.
  await page.getByTestId('undo').click();
  await expect(a1).toHaveText('5');
  await expect.poll(() => css(a1, 'background-color')).not.toBe('rgb(255, 199, 206)');
  await app.close();
});

test('formatting 3: dashboard table inherits the source styling; per-table toggle', async () => {
  test.setTimeout(90_000);
  const { app, page } = await launch();
  await openWorkbook(page, GINZU);
  await loadSpec(app, {
    title: 'Valuation inputs',
    layout: [
      { id: 'kpi-rev', x: 0, y: 0, w: 3, h: 3 },
      { id: 'tbl-in', x: 0, y: 3, w: 7, h: 8 },
    ],
    components: [
      { id: 'kpi-rev', type: 'kpi', title: 'Revenues', binding: "'Input sheet'!B11", options: {} },
      { id: 'tbl-in', type: 'table', title: 'Inputs as in the workbook', binding: "'Input sheet'!A10:B24", options: { headerRow: false } },
    ],
  });
  const b11 = gridCell(page, 11, 'B', 'table-grid');
  await expect(b11).toHaveText('$21,765.40');
  await expect.poll(() => css(b11, 'background-color')).toBe(YELLOW);
  await page.screenshot({ path: join(SHOTS, 'dashboard-workbook-table-light.png') });
  const toggle = page.getByTestId('table-style-toggle');
  await expect(toggle).toHaveAttribute('data-style', 'workbook');
  await toggle.click({ force: true });
  await expect(toggle).toHaveAttribute('data-style', 'app');
  await expect.poll(() => css(b11, 'background-color')).not.toBe(YELLOW);
  await app.close();
});

test('formatting 4: Checks tab counts near-matches and array cells and lists formatting not reproduced (SYNTHETIC)', async () => {
  const file = synthetic(
    'checks.xlsx',
    `<sheetData>${rows([cell('A1', 1), cell('A2', 2), cell('B1', 0.33333333334, { f: 'A1/3' }), '<c r="C1"><f t="array" ref="C1:C2">A1:A2*2</f><v>2</v></c>', cell('C2', 4)])}</sheetData><conditionalFormatting sqref="A1:A2"><cfRule type="iconSet" priority="1"><iconSet iconSet="3Stars"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule></conditionalFormatting>`,
  );
  const { app, page } = await launch();
  await openWorkbook(page, file);
  await expect(page.getByTestId('status-parity-notes')).toContainText('1 near-match');
  await page.getByTestId('status-parity').click();
  await expect(page.getByTestId('checks-count-near-match')).toHaveAttribute('data-count', '1');
  await expect(page.getByTestId('checks-count-mismatch')).toHaveAttribute('data-count', '0');
  await expect(page.getByTestId('checks-array-cells')).toHaveAttribute('data-count', '2');
  await expect(page.getByTestId('checks-caveats')).toBeVisible();
  await expect(page.getByTestId('checks-formatting')).toContainText('3Stars');
  await expect(page.locator('[data-testid="checks-issue"][data-addr="S!B1"]')).toContainText('Near-match');
  await page.screenshot({ path: join(SHOTS, 'checks-formatting-light.png') });
  // Array formula: selecting a non-anchor cell says where its formula is.
  await page.getByTestId('tab-sheet-S').click();
  await gridCell(page, 2, 'C').click();
  await expect(page.getByTestId('formula-array-hint')).toContainText('part of the array formula in C1');
  await app.close();
});

test('formatting 5: a 50,000-row styled sheet with conditional formats loads and scrolls by visible window (SYNTHETIC)', async () => {
  test.setTimeout(180_000);
  const N = 50_000;
  const lines: string[] = [];
  for (let r = 1; r <= N; r++) lines.push(`<row r="${r}">${cell(`A${r}`, (r * 7) % 1000)}${cell(`B${r}`, (r * 13) % 1000)}${cell(`C${r}`, ((r * 7) % 1000) + ((r * 13) % 1000), { f: `A${r}+B${r}` })}</row>`);
  const file = synthetic(
    'big.xlsx',
    `<sheetData>${lines.join('')}</sheetData><conditionalFormatting sqref="A1:A${N}"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>900</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="C1:C${N}"><cfRule type="colorScale" priority="2"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFF8696B"/><color rgb="FF63BE7B"/></colorScale></cfRule></conditionalFormatting>`,
  );
  const { app, page } = await launch();
  await openWorkbook(page, file);
  const t0 = Date.now();
  await page.getByTestId('tab-sheet-S').click();
  await expect(gridCell(page, 1, 'C')).toHaveText(String(7 + 13));
  await expect.poll(() => css(gridCell(page, 1, 'C'), 'background-color')).not.toBe('rgba(0, 0, 0, 0)');
  const firstPaintMs = Date.now() - t0;
  // Jump far down (reveal scrolls the grid) and time until the cells there are drawn with their formats.
  const jumps: number[] = [];
  for (const row of [40_000, 12_345, 49_999]) {
    const t = Date.now();
    await page.getByTestId('sheet-tab-grid').locator('.ag-grid-viewport').evaluate((el, r) => (el.scrollTop = (r - 10) * 20), row);
    await expect(gridCell(page, row, 'A')).toHaveText(String((row * 7) % 1000), { timeout: 10_000 });
    const v = (row * 7) % 1000;
    if (v > 900) await expect.poll(() => css(gridCell(page, row, 'A'), 'background-color')).toBe('rgb(255, 199, 206)');
    jumps.push(Date.now() - t);
  }
  // Scrolling through 2,000 rows in steps.
  const t1 = Date.now();
  const vp = page.getByTestId('sheet-tab-grid').locator('.ag-grid-viewport');
  for (let i = 0; i < 40; i++) {
    await vp.evaluate((el) => (el.scrollTop += 1000));
    await page.waitForTimeout(16);
  }
  const top = await vp.evaluate((el) => Math.floor(el.scrollTop / 20) + 5);
  await expect(gridCell(page, top, 'A')).toHaveText(String((top * 7) % 1000), { timeout: 10_000 });
  const scrollMs = Date.now() - t1;
  console.log(JSON.stringify({ rows: N, firstPaintMs, jumpMs: jumps, scroll40StepsMs: scrollMs }));
  expect(firstPaintMs).toBeLessThan(20_000);
  for (const j of jumps) expect(j).toBeLessThan(10_000);
  await app.close();
});
