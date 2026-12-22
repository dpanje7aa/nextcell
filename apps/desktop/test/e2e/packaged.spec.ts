/**
 * Smoke test of the packaged app (the installer build), run only when PACKAGED_APP points at
 * its executable, e.g. release/mac-arm64/NextCell.app/Contents/MacOS/NextCell. It proves what
 * packaging can break: the engine process starts from inside the archive, the native add-on
 * loads from the unpacked files, and the bundled resources are found.
 */
import { existsSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import { launch, openWorkbook } from './helpers';

test.skip(!process.env.PACKAGED_APP, 'set PACKAGED_APP to the packaged executable');

test('packaged app opens a workbook with the real engine and finds its resources', async () => {
  const { app, page } = await launch();
  try {
    expect(await app.evaluate(({ app: a }) => a.isPackaged)).toBe(true);
    expect(await app.evaluate(({ app: a }) => a.getName())).toBe('NextCell');
    await openWorkbook(page);
    const state = await page.evaluate(() => window.api.getState());
    expect(state.workbook?.coreKind).toBe('real');
    await expect.poll(async () => (await page.evaluate(() => window.api.getState())).workbook?.readOnly ?? null, { timeout: 30_000 }).toBeNull();
    const wb = (await page.evaluate(() => window.api.getState())).workbook!;
    expect(wb.parity.total).toBeGreaterThan(0);
    expect(wb.parity.counts.mismatch).toBe(0);
    // Resources live outside the archive so other programs can open them by path.
    const dir = await app.evaluate(() => {
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      return (globalThis as any).__app.resourcesDir as string | undefined;
    });
    if (dir) {
      expect(dir).toContain('app.asar.unpacked');
      expect(existsSync(`${dir}/mcp-stdio-bridge.mjs`)).toBe(true);
    }
  } finally {
    await app.close();
  }
});
