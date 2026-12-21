/**
 * Build from scratch, end to end with the real engine: a new workbook, an agent (this test,
 * over the app's MCP server, as the agent CLI would) builds a small model with the build tools,
 * the user reviews and accepts the draft, saves it, and reopening the saved file gives the same
 * values, formulas and formatting with every formula matching. Two screenshots.
 */
import { expect, test, type ElectronApplication, type Page } from '@playwright/test';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js';
import { join } from 'node:path';
import { launch, mcpEndpoint, ROOT, tempDir } from './helpers';

const OUT = join(ROOT, 'screenshots');

async function mcpClient(app: ElectronApplication): Promise<Client> {
  const { url, token } = await mcpEndpoint(app);
  const client = new Client({ name: 'test-agent', version: '0' });
  await client.connect(new StreamableHTTPClientTransport(new URL(url), { requestInit: { headers: { Authorization: `Bearer ${token}` } } }));
  return client;
}

async function tool(c: Client, name: string, args: Record<string, unknown>): Promise<string> {
  const r = await c.callTool({ name, arguments: args });
  const t = ((r.content as { text: string }[]) ?? [])[0]?.text ?? '';
  if (r.isError) throw new Error(`${name}: ${t}`);
  return t;
}

const cells = (page: Page, sheet: string, range: string) =>
  page.evaluate(([s, r]) => window.api.getCells(s, r).then((g) => g.map((row) => row.map((c) => [c.formatted, c.formula ?? '']))), [sheet, range] as const);

test('new workbook → agent builds a model in a draft → review → accept → save → reopen with full parity', async () => {
  const dir = tempDir('nextcell-build-');
  const { app, page } = await launch();
  await page.getByTestId('new-workbook').click();
  await expect(page.getByTestId('new-badge')).toBeVisible();
  await expect(page.getByTestId('status-parity')).toContainText('New workbook: nothing to check against');
  await expect(page.getByTestId('auto-accept-toggle')).not.toBeChecked();

  const agent = await mcpClient(app);
  await tool(agent, 'rename_sheet', { sheet: 'Sheet1', name: 'Inputs' });
  await tool(agent, 'write_range', { sheet: 'Inputs', range: 'A1', values: [['Assumption', 'Value'], ['Units sold', 12000], ['Price', 24.5], ['Unit cost', 9.75], ['Growth', '6%']] });
  await tool(agent, 'define_name', { name: 'Units', refers_to: 'Inputs!$B$2' });
  await tool(agent, 'define_name', { name: 'Price', refers_to: 'Inputs!$B$3' });
  await tool(agent, 'define_name', { name: 'Unit_cost', refers_to: 'Inputs!$B$4' });
  await tool(agent, 'define_name', { name: 'Growth', refers_to: 'Inputs!$B$5' });
  await tool(agent, 'format_range', { sheet: 'Inputs', range: 'A1:B1', bold: true, fill: '#1F4E79', font_color: '#FFFFFF', border: 'bottom' });
  await tool(agent, 'format_range', { sheet: 'Inputs', range: 'B2:B5', fill: '#FFF2CC', font_color: '#0000FF' });
  await tool(agent, 'set_column_widths', { sheet: 'Inputs', columns: 'A', width: 18 });
  await tool(agent, 'create_sheet', { name: 'Model' });
  await tool(agent, 'write_range', { sheet: 'Model', range: 'A1', values: [['Year', 'Units', 'Revenue', 'Gross profit'], [1, '=Units', null, null], [2, '=B2*(1+Growth)', null, null], [3, '=B3*(1+Growth)', null, null]] });
  await tool(agent, 'write_range', { sheet: 'Model', range: 'C2:C4', fill_formula: '=B2*Price' });
  const gp = await tool(agent, 'write_range', { sheet: 'Model', range: 'D2:D4', fill_formula: '=C2-B2*Unit_cost' });
  expect(gp).toContain('⟨"=C4-B4*Unit_cost"⟩');
  await tool(agent, 'format_range', { sheet: 'Model', range: 'A1:D1', bold: true, fill: '#1F4E79', font_color: '#FFFFFF', align: 'center' });
  await tool(agent, 'format_range', { sheet: 'Model', range: 'B2:B4', number_format: '#,##0' });
  await tool(agent, 'format_range', { sheet: 'Model', range: 'C2:D4', number_format: '$#,##0.00', border: 'outline' });
  await tool(agent, 'set_column_widths', { sheet: 'Model', columns: 'A:D', width: 14 });
  await tool(agent, 'freeze_panes', { sheet: 'Model', rows: 1, columns: 0 });
  await tool(agent, 'create_sheet', { name: 'Summary' });
  await tool(agent, 'write_range', { sheet: 'Summary', range: 'A1', values: [['Total revenue', '=SUM(Model!C2:C4)'], ['Total gross profit', '=SUM(Model!D2:D4)']] });
  await tool(agent, 'merge_cells', { sheet: 'Summary', range: 'A4:B4' });

  // The draft bar; nothing accepted yet (the dashboard's workbook still has only Sheet1).
  const bar = page.getByTestId('draft-summary');
  await expect(bar).toContainText('Draft from the agent: 30 cells, 3 sheets');
  expect(await page.evaluate(() => window.api.getState().then((s) => s.workbook!.sheets.map((x) => x.name)))).toEqual(['Sheet1']);

  // The draft in a sheet tab (highlighted) — screenshot of a from-scratch workbook in review.
  await page.getByTestId('tab-sheet-Model').click();
  await expect(page.getByTestId('draft-only-sheet')).toBeVisible();
  await expect(page.locator('[data-testid="sheet-tab-grid"] .cell-draft').first()).toBeVisible();
  await expect(page.locator('[data-testid="sheet-tab-grid"]')).toContainText('$330,338.40');
  await page.screenshot({ path: join(OUT, 'build-from-scratch-draft-light.png') });

  // Review dialog: grouped by sheet, old → new with formulas.
  await page.getByTestId('draft-review').click();
  const dlg = page.getByTestId('draft-review-dialog');
  await expect(dlg).toBeVisible();
  await expect(page.getByTestId('draft-cell-Model!D4')).toContainText('=C4-B4*Unit_cost');
  await expect(page.getByTestId('draft-cell-Summary!B1')).toContainText('=SUM(Model!C2:C4)');
  await page.screenshot({ path: join(OUT, 'build-draft-review-light.png') });
  await page.getByTestId('draft-accept-all-review').click();
  await expect(dlg).toBeHidden();
  await expect(page.getByTestId('draft-bar')).toBeHidden();
  expect(await page.evaluate(() => window.api.getState().then((s) => s.workbook!.sheets.map((x) => x.name)))).toEqual(['Inputs', 'Model', 'Summary']);
  // Expected values computed by hand: units 12000·1.06^(year-1), revenue = units·24.5, gross profit = units·(24.5−9.75).
  // (The engine gives a SUM of currency cells the currency format, as Excel does.)
  expect(await cells(page, 'Summary', 'A1:B2')).toEqual([
    [['Total revenue', ''], ['$935,978.40', '=SUM(Model!C2:C4)']],
    [['Total gross profit', ''], ['$563,497.20', '=SUM(Model!D2:D4)']],
  ]);
  const modelBefore = await cells(page, 'Model', 'A1:D4');
  expect(modelBefore[3]).toEqual([['3', ''], ['13,483', '=B3*(1+Growth)'], ['$330,338.40', '=B4*Price'], ['$198,877.20', '=C4-B4*Unit_cost']]);

  // Save (new workbook: the dialog, then the native save dialog, stubbed here).
  const target = join(dir, 'Built model.xlsx');
  await app.evaluate(({ dialog }, p) => {
    dialog.showSaveDialog = (async () => ({ canceled: false, filePath: p })) as typeof dialog.showSaveDialog;
  }, target);
  await page.keyboard.press('Meta+S');
  const save = page.getByTestId('save-dialog');
  await expect(save).toBeVisible();
  await expect(page.getByTestId('save-no-losses')).toBeVisible();
  await page.getByTestId('save-copy').click();
  await expect(page.getByTestId('save-done-parity')).toHaveText('11 of 11');
  await page.getByTestId('save-ok').click();
  await expect(page.getByTestId('status-parity')).toContainText('Parity of saved file 11/11');
  await expect(page.getByTestId('new-badge')).toBeHidden();

  // Reopen the saved file (a fresh engine process): same values, formulas, formatting; full parity.
  const stylesOf = (sheet: string, range: string) =>
    page.evaluate(
      async ([s, r]) => {
        const t = (await window.api.workbookStyles())!;
        const g = (await window.api.getStyles(s, r))!;
        for (const [id, st] of g.added ?? []) t.styles[id] = st;
        // Objects (compared regardless of key order).
        return g.ids.map((row) => row.map((id) => t.styles[id] ?? {}));
      },
      [sheet, range] as const,
    );
  const before = { model: modelBefore, summary: await cells(page, 'Summary', 'A1:B2'), inputs: await cells(page, 'Inputs', 'A1:B5'), styles: await stylesOf('Model', 'A1:D4'), inStyles: await stylesOf('Inputs', 'A1:B5') };
  const layoutBefore = await page.evaluate(() => window.api.sheetLayout('Model'));
  await page.evaluate((p) => window.api.openPath(p), target);
  await expect(page.getByTestId('status-parity')).toContainText('Parity as opened 11/11');
  const after = { model: await cells(page, 'Model', 'A1:D4'), summary: await cells(page, 'Summary', 'A1:B2'), inputs: await cells(page, 'Inputs', 'A1:B5'), styles: await stylesOf('Model', 'A1:D4'), inStyles: await stylesOf('Inputs', 'A1:B5') };
  expect(after).toEqual(before);
  expect(after.styles[0][0]).toMatchObject({ fill: '#1F4E79', hAlign: 'center', font: { bold: true, color: '#FFFFFF' } });
  const layoutAfter = await page.evaluate(() => window.api.sheetLayout('Model'));
  expect(layoutAfter).toEqual(layoutBefore);
  const report = await page.evaluate(() => window.api.parityReport());
  expect(report.counts.match).toBe(report.totalFormulaCells);
  expect(report.totalFormulaCells).toBe(11);
  await app.close();
});
