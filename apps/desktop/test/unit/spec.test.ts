import { describe, expect, it } from 'vitest';
import { mkdtempSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DashboardSpec, emptySpec } from '@shared/spec';
import { buildComponent, findSlot } from '../../src/main/specStore';
import { AppSession } from '../../src/main/session';
import { createCalcCore } from '@app/calc-core';
import { createLocalCore } from '../../src/main/core/remote';
import fixture from '../fixtures/all-components.json';

describe('spec schema', () => {
  it('accepts the eight-component fixture', () => {
    const r = DashboardSpec.safeParse(fixture);
    expect(r.success).toBe(true);
    expect(new Set(r.data!.components.map((c) => c.type)).size).toBe(8);
  });
  it('rejects a chart without chartType and unknown options', () => {
    expect(() => buildComponent(emptySpec('t'), { type: 'chart', binding: 'A1:B2', options: {} })).toThrow(/chartType/);
    expect(() => buildComponent(emptySpec('t'), { type: 'kpi', binding: 'A1', options: { bogus: 1 } })).toThrow();
  });
  it('auto-places KPIs in a row', () => {
    expect(findSlot([{ x: 0, y: 0, w: 3, h: 3 }], 3, 3)).toEqual({ x: 3, y: 0 });
    expect(findSlot([{ x: 0, y: 0, w: 12, h: 1 }], 6, 8)).toEqual({ x: 0, y: 1 });
  });
});

describe('session', () => {
  it('adds, validates bindings, undoes and persists', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'sess-'));
    const s = new AppSession(createLocalCore(createCalcCore(), 'real'), dir);
    await s.open(join(import.meta.dirname, '../fixtures/Portfolio.xlsx'));
    expect(() => s.addComponent({ type: 'kpi', binding: 'Nope!A1' })).toThrow(/Unknown sheet/);
    expect(() => s.addComponent({ type: 'kpi', binding: 'Summary!B2:B3' })).toThrow(/single cell/);
    s.addComponent({ type: 'kpi', title: 'NAV', binding: 'TotalNAV' });
    s.addComponent({ type: 'table', title: 'Holdings', binding: 'Holdings' });
    expect(s.spec!.components.map((c) => c.id)).toEqual(['kpi-1', 'table-1']);
    await s.undo();
    expect(s.spec!.components).toHaveLength(1);
    await s.redo();
    expect(s.spec!.components).toHaveLength(2);
    const saved = JSON.parse(readFileSync(join(s.workDir!, 'dashboard.json'), 'utf8'));
    expect(saved.components).toHaveLength(2);
    // Cell edits are undoable too.
    await s.setCell('Inputs', 'B2', '2');
    expect((await s.requireWorkbook().getCell('Inputs', 'B2')).value).toBe(2);
    await s.undo();
    expect((await s.requireWorkbook().getCell('Inputs', 'B2')).value).toBe(1.08);
  });
});
