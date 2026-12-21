/**
 * Building workbooks in the app (real calc core, in process): new workbooks, operations with
 * undo, the agent's draft (accept all / selected, discard, replay after user edits), the
 * auto-accept choice, saving with verification, and the build tools over MCP.
 */
import { describe, expect, it } from 'vitest';
import { copyFileSync, existsSync, mkdtempSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { createCalcCore } from '@app/calc-core';
import { createLocalCore } from '../../src/main/core/remote';
import { AppSession } from '../../src/main/session';
import { createWorkbookMcpServer } from '../../src/main/mcp/tools';
import { BUILD_WORKFLOW_PROMPT } from '../../src/main/mcp/buildPrompt';
import { formatOp, writeArea } from '../../src/main/mcp/buildTools';

const FIXTURE = join(import.meta.dirname, '../fixtures/Portfolio.xlsx');

function setup(confirm: 'allowed' | 'denied' = 'denied') {
  const dir = mkdtempSync(join(tmpdir(), 'build-'));
  const asked: string[] = [];
  const session = new AppSession(createLocalCore(createCalcCore(), 'real'), join(dir, 'data'), async (req) => {
    asked.push(`${req.sheet}!${req.ref}`);
    return confirm;
  });
  return { dir, session, asked };
}

async function mcp(session: AppSession) {
  const server = createWorkbookMcpServer(session, { onReport: () => {} });
  const [a, b] = InMemoryTransport.createLinkedPair();
  await server.connect(a);
  const client = new Client({ name: 't', version: '0' });
  await client.connect(b);
  return async (name: string, args: Record<string, unknown> = {}) => {
    const r = await client.callTool({ name, arguments: args });
    return { text: (r.content as { text: string }[])[0].text, isError: r.isError === true };
  };
}

const value = async (session: AppSession, sheet: string, ref: string) => (await session.requireWorkbook().getCell(sheet, ref)).value;

describe('new workbook and operations', () => {
  it('starts empty, claims no parity, and every batch is one undo step', async () => {
    const { session } = setup();
    const s = await session.newWorkbook();
    expect(s).toMatchObject({ isNew: true, parityBasis: 'new', fileName: 'Untitled workbook', path: '', dirty: false, canBuild: true });
    expect(s.parity.total).toBe(0);
    expect(session.sheetRange('Sheet1')).toEqual({ sheet: 'Sheet1', range: 'A1:Z50' });
    await session.applyOps([{ op: 'writeRange', sheet: 'Sheet1', range: 'A1:A2', inputs: [[2], ['=A1*10']] }], 'Write');
    await session.applyOps([{ op: 'renameSheet', sheet: 'Sheet1', name: 'Model' }, { op: 'addSheet', name: 'Out' }], 'Structure');
    expect(session.summary!.sheets.map((x) => x.name)).toEqual(['Model', 'Out']);
    expect(session.summary!.dirty).toBe(true);
    await session.undo();
    expect(session.summary!.sheets.map((x) => x.name)).toEqual(['Sheet1']);
    expect(await value(session, 'Sheet1', 'A2')).toBe(20);
    await session.undo();
    expect(await value(session, 'Sheet1', 'A2')).toBe(null);
    await session.redo();
    await session.redo();
    expect(session.summary!.sheets.map((x) => x.name)).toEqual(['Model', 'Out']);
    expect(await value(session, 'Model', 'A2')).toBe(20);
    // A failing batch changes nothing and adds no undo step.
    const before = session.history().undoLabel;
    await expect(session.applyOps([{ op: 'addSheet', name: 'X' }, { op: 'deleteSheet', sheet: 'Nope' }], 'Bad')).rejects.toThrow(/Nothing was changed/);
    expect(session.summary!.sheets.map((x) => x.name)).toEqual(['Model', 'Out']);
    expect(session.history().undoLabel).toBe(before);
  });
});

describe('the agent draft', () => {
  it('keeps agent edits out of the accepted workbook until accepted; accept is one undo step', async () => {
    const { session } = setup();
    await session.newWorkbook();
    const r1 = await session.agentApply([{ op: 'renameSheet', sheet: 'Sheet1', name: 'Inputs' }, { op: 'writeRange', sheet: 'Inputs', range: 'A1:B1', inputs: [['Rate', 0.1]] }], 'inputs');
    const r2 = await session.agentApply([{ op: 'addSheet', name: 'Calc' }, { op: 'writeRange', sheet: 'Calc', range: 'A1', inputs: [['=Inputs!B1*100']] }], 'calc');
    expect(r1.drafted && r2.drafted).toBe(true);
    // Accepted workbook unchanged; the agent's view has the draft.
    expect(session.summary!.sheets.map((x) => x.name)).toEqual(['Sheet1']);
    expect((await (await session.agentWorkbook()).getCell('Calc', 'A1')).value).toBe(10);
    expect(session.summary!.draft).toMatchObject({ changes: 2, cells: 3, sheets: 2, cellsBySheet: { Inputs: ['A1', 'B1'], Calc: ['A1'] } });
    expect(() => session.resolve('Calc!A1')).toThrow(/only in the agent's draft/);
    const review = (await session.draftReview())!;
    expect(review.changes.map((c) => c.label)).toEqual(['inputs', 'calc']);
    expect(review.sheets.find((x) => x.sheet === 'Calc')!.cells[0]).toEqual({ ref: 'A1', old: null, new: { formatted: '10', formula: '=Inputs!B1*100', error: false }, changes: [2] });
    expect(review.removedSheets).toEqual(['Sheet1']);
    // Accepting only the second fails (it needs the first) and accepts nothing.
    await expect(session.acceptDraft([2])).rejects.toThrow(/Nothing was accepted: on their own the selected changes would compute differently from the draft at Calc!A1 \(#REF! instead of 10\)/);
    expect(session.summary!.sheets.map((x) => x.name)).toEqual(['Sheet1']);
    expect(session.history().canRedo).toBe(false);
    await session.acceptDraft([1]);
    expect(session.summary!.sheets.map((x) => x.name)).toEqual(['Inputs']);
    expect(session.summary!.draft).toMatchObject({ changes: 1, cells: 1 });
    await session.acceptDraft();
    expect(session.draft).toBeNull();
    expect(session.summary!.draft).toBeNull();
    expect(await value(session, 'Calc', 'A1')).toBe(10);
    expect(session.history().undoLabel).toMatch(/^Accept agent changes \(all, 1 cell\)/);
    await session.undo();
    expect(session.summary!.sheets.map((x) => x.name)).toEqual(['Inputs']);
  });

  it('replays onto user edits, drops what no longer applies, and discards', async () => {
    const { session } = setup();
    await session.newWorkbook();
    await session.applyOps([{ op: 'writeRange', sheet: 'Sheet1', range: 'A1', inputs: [[5]] }], 'Write');
    await session.agentApply([{ op: 'writeRange', sheet: 'Sheet1', range: 'B1', inputs: [['=A1*2']] }], 'double');
    await session.agentApply([{ op: 'writeRange', sheet: 'Other', range: 'A1', inputs: [[1]] }], 'bad').catch((e) => e);
    expect(session.summary!.draft!.changes).toBe(1);
    // The user edits the accepted workbook: the draft follows.
    await session.setCell('Sheet1', 'A1', '7');
    expect((await (await session.agentWorkbook()).getCell('Sheet1', 'B1')).value).toBe(14);
    expect(await value(session, 'Sheet1', 'B1')).toBe(null);
    // A user rename makes a later-added draft change set fail on replay: it is dropped with a note.
    await session.agentApply([{ op: 'writeRange', sheet: 'Sheet1', range: 'C1', inputs: [['x']] }], 'label');
    await session.applyOps([{ op: 'renameSheet', sheet: 'Sheet1', name: 'Main' }], 'Rename');
    await session.agentWorkbook();
    expect(session.draft).toBeNull();
    await session.undo(); // rename undone; nothing to replay any more
    expect(session.summary!.sheets.map((x) => x.name)).toEqual(['Sheet1']);
    await session.agentApply([{ op: 'writeRange', sheet: 'Sheet1', range: 'D1', inputs: [[1]] }], 'one');
    await session.discardDraft();
    expect(session.draft).toBeNull();
    expect(await value(session, 'Sheet1', 'D1')).toBe(null);
  });

  it('auto-accept is the user’s choice for new workbooks only', async () => {
    const { session, dir } = setup();
    const file = join(dir, 'Portfolio.xlsx');
    copyFileSync(FIXTURE, file);
    await session.open(file);
    expect(() => session.setAutoAccept(true)).toThrow(/only available for a new workbook/);
    await session.newWorkbook();
    session.setAutoAccept(true);
    const r = await session.agentApply([{ op: 'writeRange', sheet: 'Sheet1', range: 'A1', inputs: [[3]] }], 'direct');
    expect(r.drafted).toBe(false);
    expect(await value(session, 'Sheet1', 'A1')).toBe(3);
    expect(session.history().undoLabel).toBe('Agent: direct');
  });
});

describe('saving', () => {
  it('a new workbook saves, verifies, and then has real parity; the original file is never overwritten by default', async () => {
    const { session, dir } = setup();
    await session.newWorkbook();
    await session.applyOps(
      [
        { op: 'renameSheet', sheet: 'Sheet1', name: 'Model' },
        { op: 'writeRange', sheet: 'Model', range: 'A1:B3', inputs: [['Units', 120], ['Price', 9.5], ['Revenue', '=B1*B2']] },
        { op: 'defineName', name: 'Revenue', refersTo: 'Model!$B$3' },
        { op: 'formatRange', sheet: 'Model', range: 'B3', style: { numberFormat: '#,##0.00', font: { bold: true } } },
      ],
      'Build',
    );
    await session.agentApply([{ op: 'writeRange', sheet: 'Model', range: 'C1', inputs: [['draft only']] }], 'note');
    const prep = await session.savePrepare();
    expect(prep).toMatchObject({ isNew: true, losses: [], macroEnabled: false, canOverwrite: false, ownPath: false, draftChanges: 1, formulaCells: 1 });
    const out = await session.saveTo(join(dir, 'model.xlsx'));
    expect(out).toMatchObject({ fileName: 'model.xlsx', formulaCells: 1, parity: { total: 1, match: 1, issues: 0 } });
    expect(session.summary).toMatchObject({ isNew: false, parityBasis: 'saved', dirty: false, fileName: 'model.xlsx' });
    expect(session.parityReport().counts.match).toBe(1);
    // The draft is not in the file.
    const re = await createCalcCore().loadWorkbook(join(dir, 'model.xlsx'));
    expect(re.getCell('Model', 'C1').value).toBe(null);
    expect(re.getCell('Model', 'B3')).toMatchObject({ value: 1140, formatted: '1,140.00', formula: '=B1*B2' });
    expect(re.definedNames()).toEqual([{ name: 'Revenue', refersTo: 'Model!$B$3', scope: null }]);
    // The dashboard travels with the saved file.
    expect(existsSync(join(session.workDir!, 'dashboard.json'))).toBe(true);
    expect(JSON.parse(readFileSync(join(session.workDir!, 'source.json'), 'utf8')).path).toBe(join(dir, 'model.xlsx'));
    // A later save may go to the file NextCell wrote itself.
    expect((await session.savePrepare()).ownPath).toBe(true);

    // An opened file: overwriting needs the explicit choice.
    const file = join(dir, 'Portfolio.xlsx');
    copyFileSync(FIXTURE, file);
    await session.open(file);
    const before = readFileSync(file);
    await expect(session.saveTo(file)).rejects.toThrow(/Overwrite original/);
    expect(readFileSync(file).equals(before)).toBe(true);
    const p = await session.savePrepare();
    expect(p).toMatchObject({ isNew: false, canOverwrite: true, ownPath: false, macroEnabled: false });
    expect(p.losses).toEqual([]);
    expect(session.suggestedSavePath('/home')).toBe(join(dir, 'Portfolio (NextCell).xlsx'));
  });
});

describe('build tools over MCP', () => {
  it('write into the draft, echo results as data, and set_cell skips the dialog only while a draft is active', async () => {
    const { session, dir, asked } = setup('denied');
    const file = join(dir, 'Portfolio.xlsx');
    copyFileSync(FIXTURE, file);
    await session.open(file);
    const call = await mcp(session);
    // No draft yet: set_cell still asks the user (who declines here).
    const declined = await call('set_cell', { cell: 'Inputs!B2', input: '1' });
    expect(declined.text).toMatch(/declined/);
    expect(asked).toEqual(['Inputs!B2']);
    const made = await call('create_sheet', { name: 'Scenario' });
    expect(made.text).toMatch(/Done in the draft: create sheet "Scenario"/);
    const w = await call('write_range', { sheet: 'Scenario', range: 'A1', values: [['NAV', '=Holdings!D10'], ['Twice', '=B1*2']] });
    expect(w.text).toMatch(/^<workbook_data/);
    expect(w.text).toMatch(/r2: "Twice" \| ".*" ⟨"=B1\*2"⟩/);
    const fill = await call('write_range', { sheet: 'Scenario', range: 'C1:C2', fill_formula: '=B1/1000' });
    expect(fill.isError).toBe(false);
    const fmt = await call('format_range', { sheet: 'Scenario', range: 'A1:C2', bold: true, fill: '#FFF2CC', border: 'outline', number_format: '#,##0' });
    expect(fmt.isError).toBe(false);
    expect((await call('define_name', { name: 'NAV_x2', refers_to: 'Scenario!$B$2' })).isError).toBe(false);
    expect((await call('merge_cells', { sheet: 'Scenario', range: 'D1:E1' })).isError).toBe(false);
    expect((await call('freeze_panes', { sheet: 'Scenario', rows: 1, columns: 0 })).isError).toBe(false);
    expect((await call('set_column_widths', { sheet: 'Scenario', columns: 'A:C', width: 14 })).isError).toBe(false);
    const bad = await call('rename_sheet', { sheet: 'Scenario', name: 'Inputs' });
    expect(bad).toMatchObject({ isError: true });
    expect(bad.text).toMatch(/nothing was changed/);
    // Draft active: set_cell goes into the draft without a dialog.
    const sc = await call('set_cell', { cell: 'Scenario!A3', input: 'note' });
    expect(sc.text).toMatch(/Draft: set/);
    expect(asked).toEqual(['Inputs!B2']);
    // Reads see the draft; the dashboard's workbook does not.
    expect((await call('read_range', { sheet: 'Scenario', range: 'A1:B2' })).text).toMatch(/"NAV"/);
    expect(session.summary!.sheets.some((s) => s.name === 'Scenario')).toBe(false);
    expect(session.summary!.draft!.changes).toBe(9);
    const insp = await call('inspect_workbook');
    expect(insp.text).toMatch(/Draft: 9 change sets/);
    await session.acceptDraft();
    expect(session.summary!.sheets.map((s) => s.name)).toContain('Scenario');
    expect(session.summary!.definedNames.map((n) => n.name)).toContain('NAV_x2');
    const nav = (await session.requireWorkbook().getCell('Holdings', 'D10')).value as number;
    expect(await value(session, 'Scenario', 'B2')).toBeCloseTo(nav * 2, 9);
    const layout = await session.requireWorkbook().sheetLayout('Scenario');
    expect(layout).toMatchObject({ merges: ['D1:E1'], frozenRows: 1 });
  });

  it('helpers and prompt', () => {
    expect(writeArea({ range: 'B2', values: [[1, 2], [3, 4]] })).toBe('B2:C3');
    expect(() => writeArea({ range: 'B2:B3', values: [[1, 2]] })).toThrow(/is 2x1 but values are 1x2/);
    expect(() => writeArea({ range: 'B2', values: [[1, 2], [3]] })).toThrow(/same number of cells/);
    expect(formatOp({ sheet: 'S', range: 'A1:B2', border: 'outline', font_color: '0000ff' })).toEqual({ op: 'formatRange', sheet: 'S', range: 'A1:B2', style: { font: { color: '#0000FF' } }, outline: { style: 'thin', color: '#000000' } });
    expect(BUILD_WORKFLOW_PROMPT).toMatch(/never ask them to turn on auto-accept/);
    expect(BUILD_WORKFLOW_PROMPT).toMatch(/Never type a number into a formula/);
  });
});
