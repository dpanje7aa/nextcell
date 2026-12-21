/**
 * Crash containment: IronCalc aborts (SIGABRT, uncatchable) on some malformed
 * files. The engine runs in a child process per workbook, so the app must
 * survive, say what happened, and keep (or reopen) the user's workbook.
 */
import { test, expect } from '@playwright/test';
import { join } from 'node:path';
import { FIXTURES, launch, openWorkbook, ROOT, WORKBOOK } from './helpers';

const ABORTS = join(FIXTURES, 'no-cellstyles.xlsx');

async function enginePid(app: import('@playwright/test').ElectronApplication): Promise<number | undefined> {
  return app.evaluate(() => (globalThis as unknown as { __app: { session: { workbook?: { pid?: number } } } }).__app.session.workbook?.pid);
}

test('crash: a file that aborts the engine shows an error; the open workbook keeps working', async () => {
  const { app, page } = await launch({ env: { CALC_CORE: 'real' } });
  await openWorkbook(page);
  await expect(page.getByTestId('core-kind')).toHaveText('real');
  const pidBefore = await enginePid(app);

  const err = await page.evaluate((p) => window.api.openPath(p).then(() => null, (e: Error) => e.message), ABORTS);
  expect(err).toMatch(/Could not open no-cellstyles\.xlsx: the calculation engine crashed/);
  expect(err).toMatch(/index out of bounds/);

  // The app is alive, the previous workbook is still open in its own engine.
  expect(await app.evaluate(() => 1 + 1)).toBe(2);
  expect(await enginePid(app)).toBe(pidBefore);
  await expect(page.getByText('/ Portfolio.xlsx')).toBeVisible();
  await page.evaluate(() => window.api.setCell('Inputs', 'B2', '1.2'));
  const b3 = await page.evaluate(() => window.api.getCell('Summary', 'B3'));
  expect(b3.value as number).toBeCloseTo(1729135 / 1.2, 4);
  await app.close();
});

/** Drop a real file on the window, through the renderer's own drop handler. */
async function dropFile(page: import('@playwright/test').Page, path: string): Promise<void> {
  await page.evaluate(() => {
    const input = document.createElement('input');
    input.type = 'file';
    input.id = '__drop-src';
    input.style.display = 'none';
    document.body.appendChild(input);
  });
  await page.setInputFiles('#__drop-src', path);
  await page.evaluate(() => {
    const input = document.getElementById('__drop-src') as HTMLInputElement;
    const dt = new DataTransfer();
    dt.items.add(input.files![0]);
    window.dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true }));
    input.remove();
  });
}

test('crash: dropping the bad file on an empty window shows the message in the drop zone, then a good file opens', async () => {
  const { app, page } = await launch({ env: { CALC_CORE: 'real' } });
  await dropFile(page, ABORTS);
  const msg = page.getByTestId('dropzone').getByTestId('open-error');
  await expect(msg).toContainText('Could not open no-cellstyles.xlsx: the calculation engine crashed while reading it');
  await expect(msg).toContainText('NextCell is still running');
  expect(await app.evaluate(() => 1 + 1)).toBe(2);
  await dropFile(page, WORKBOOK);
  await page.waitForSelector('[data-testid="view-tabs"]');
  await expect(page.getByTestId('core-kind')).toHaveText('real');
  await page.screenshot({ path: join(ROOT, 'test-results/crash-recovered.png') });
  await app.close();
});

test('crash: dropping the bad file while a workbook is open shows a banner and keeps the workbook', async () => {
  const { app, page } = await launch({ env: { CALC_CORE: 'real' } });
  await openWorkbook(page);
  await dropFile(page, ABORTS);
  const banner = page.getByTestId('open-error');
  await expect(banner).toContainText('Could not open no-cellstyles.xlsx');
  await expect(page.getByText('/ Portfolio.xlsx')).toBeVisible();
  await page.screenshot({ path: join(ROOT, 'test-results/crash-banner.png') });
  await page.getByTestId('open-error-dismiss').click();
  await expect(banner).toHaveCount(0);
  await app.close();
});

test('crash: the engine dying after load shows a clear message and the app keeps running', async () => {
  const { app, page } = await launch({ env: { CALC_CORE: 'real' } });
  await openWorkbook(page);
  const pid = await enginePid(app);
  expect(pid).toBeGreaterThan(0);
  process.kill(pid!, 'SIGABRT');
  const msg = page.getByTestId('open-error');
  await expect(msg).toBeVisible();
  await expect(msg).toContainText('The calculation engine stopped while working on Portfolio.xlsx');
  await expect(msg).toContainText('reopen the workbook');
  await expect(page.getByTestId('dropzone')).toBeVisible();
  expect(await app.evaluate(() => 1 + 1)).toBe(2);
  // Reopening works in a fresh engine process.
  await openWorkbook(page);
  expect(await enginePid(app)).not.toBe(pid);
  await expect(page.getByTestId('open-error')).toHaveCount(0);
  await app.close();
});
