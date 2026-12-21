/**
 * AppSession with the REAL calc core (in-process): content hashing and the
 * stale-dashboard check, load-time parity caching, edit counting, and slider
 * edits folding into one undo step.
 */
import { describe, expect, it } from 'vitest';
import { copyFileSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createCalcCore } from '@app/calc-core';
import { createLocalCore } from '../../src/main/core/remote';
import { AppSession } from '../../src/main/session';
import { rewriteXlsx } from '../support/xlsx';

const FIXTURE = join(import.meta.dirname, '../fixtures/Portfolio.xlsx');

function setup() {
  const dir = mkdtempSync(join(tmpdir(), 'session-'));
  const file = join(dir, 'Portfolio.xlsx');
  copyFileSync(FIXTURE, file);
  const session = new AppSession(createLocalCore(createCalcCore(), 'real'), join(dir, 'data'));
  return { dir, file, session };
}

describe('AppSession (real core)', () => {
  it('computes parity once per file contents; edits are counted, not re-checked', async () => {
    const { file, session } = setup();
    const s = await session.open(file);
    expect(s.coreKind).toBe('real');
    expect(s.contentHash).toMatch(/^[0-9a-f]{64}$/);
    expect(session.parityRuns).toBe(1);
    const report = session.parityReport();
    expect(report.totalFormulaCells).toBeGreaterThan(40);
    await session.setCell('Inputs', 'B2', '1.2');
    await session.setCell('Inputs', 'B5', '0.1');
    await session.setCell('Inputs', 'B2', '1.3');
    expect(session.parityReport()).toBe(report);
    expect(session.parityRuns).toBe(1);
    expect(session.editedCells).toBe(2);
    expect(session.summary!.editedCells).toBe(2);
    await session.undo(); // B2 back to 1.2: still edited
    await session.undo(); // B5 back to 0.062: no longer edited
    expect(session.editedCells).toBe(1);
    await session.undo(); // B2 back to the file's 1.08
    expect(session.editedCells).toBe(0);
    // Reopening the same contents reuses the load-time report.
    await session.open(file);
    expect(session.parityRuns).toBe(1);
    expect(session.parityReport()).toBe(report);
  });

  it('slider edits to one cell fold into one undo step that restores the pre-drag value', async () => {
    const { file, session } = setup();
    await session.open(file);
    for (const v of ['1.1', '1.15', '1.2', '1.25']) await session.setCell('Inputs', 'B2', v, { coalesce: true });
    expect((await session.requireWorkbook().getCell('Inputs', 'B2')).value).toBe(1.25);
    await session.undo();
    expect((await session.requireWorkbook().getCell('Inputs', 'B2')).value).toBe(1.08);
    expect(session.history().canUndo).toBe(false);
    await session.redo();
    expect((await session.requireWorkbook().getCell('Inputs', 'B2')).value).toBe(1.25);
  });

  it('marks the saved dashboard stale when the file at the same path changes, until the user answers', async () => {
    const { dir, file, session } = setup();
    await session.open(file);
    expect(session.stale).toBeNull();
    session.addComponent({ type: 'kpi', title: 'Total NAV', binding: 'Summary!B2' });
    expect(await session.bindingLabel('Summary!B2')).toBe('row “Total NAV (USD)”');
    expect(await session.bindingLabel('Holdings!A1:F10')).toBe('first row “Ticker | Shares | Price | Market Value | Weight | Return”');

    // Unchanged file: not stale.
    await session.open(file);
    expect(session.stale).toBeNull();

    // Someone saves another version over the file: B2 is now a different line item.
    const changed = join(dir, 'changed.xlsx');
    rewriteXlsx(FIXTURE, changed, 'xl/sharedStrings.xml', (x) => x.replace('Total NAV (USD)', 'Gross exposure (USD)'));
    copyFileSync(changed, file);
    const s = await session.open(file);
    expect(s.stale).toMatchObject({ reason: 'changed', hadSession: false });
    expect(session.spec!.components).toHaveLength(1); // kept until the user decides
    expect(await session.bindingLabel('Summary!B2')).toBe('row “Gross exposure (USD)”');
    // Reopening again does not silently accept the new contents.
    expect((await session.open(file)).stale?.reason).toBe('changed');

    session.resolveStale('keep');
    expect(session.stale).toBeNull();
    expect((await session.open(file)).stale).toBeNull();
    expect(session.spec!.components).toHaveLength(1);

    // Rebuild clears the dashboard (undoable).
    copyFileSync(FIXTURE, file);
    expect((await session.open(file)).stale?.reason).toBe('changed');
    session.resolveStale('rebuild');
    expect(session.spec!.components).toHaveLength(0);
    await session.undo();
    expect(session.spec!.components).toHaveLength(1);
  });

  it('a dashboard saved before content hashing is "unverified"', async () => {
    const { file, session } = setup();
    await session.open(file);
    session.addComponent({ type: 'kpi', title: 'NAV', binding: 'Summary!B2' });
    const src = join(session.workDir!, 'source.json');
    writeFileSync(src, JSON.stringify({ path: file }));
    const s = await session.open(file);
    expect(s.stale).toMatchObject({ reason: 'unverified' });
    expect(JSON.parse(readFileSync(src, 'utf8')).contentHash).toBeUndefined();
  });
});
