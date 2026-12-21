/**
 * Desktop wiring of the newer core members, with the REAL calc core on SYNTHETIC
 * workbooks (raw XML written here): exact undo/redo through cell states, number formats
 * kept on edit and restored on undo, the parity summary's near-match / array / sheet /
 * caveat fields, the agent tools' text, and the sheet-view CSS helpers.
 */
import { describe, expect, it } from 'vitest';
import { mkdtempSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { createCalcCore } from '@app/calc-core';
import type { WorkbookStyles } from '@contract';
import { createLocalCore } from '../../src/main/core/remote';
import { AppSession } from '../../src/main/session';
import { createWorkbookMcpServer } from '../../src/main/mcp/tools';
import { borderShadows, cellCss, effectiveStyle, iconDataUri, textAlign } from '../../src/renderer/src/lib/cellStyle';
import { buildRawXlsx, cell, rows, stylesXml } from '../../../../packages/calc-core/test/helpers/raw-xlsx';

const BASE = `<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>`;
const STYLES = stylesXml(`${BASE}<cellXfs count="2"><xf fontId="0" fillId="0" borderId="0"/><xf numFmtId="10" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/></cellXfs>`);

async function open(body: string) {
  const dir = mkdtempSync(join(tmpdir(), 'fmt-'));
  const file = join(dir, 'Synthetic.xlsx');
  writeFileSync(file, buildRawXlsx({ styles: STYLES, sheets: [{ name: 'S', body }] }));
  const session = new AppSession(createLocalCore(createCalcCore(), 'real'), join(dir, 'data'), async () => 'allowed');
  await session.open(file);
  return session;
}

describe('undo and redo restore cells exactly (real core, SYNTHETIC workbook)', () => {
  it('text that looks like a number, boolean or formula stays text; empty stays empty', async () => {
    const texts = ['00123', '1,000', 'TRUE', '=1+1'];
    const session = await open(`<sheetData>${rows(texts.map((t, i) => cell(`A${i + 1}`, t)))}</sheetData>`);
    const wb = session.workbook!;
    expect(wb.supports.cellState).toBe(true);
    for (const [i, t] of texts.entries()) {
      await session.setCell('S', `A${i + 1}`, '7');
      expect((await wb.getCell('S', `A${i + 1}`)).value).toBe(7);
    }
    await session.setCell('S', 'A5', '5');
    expect(session.editedCells).toBe(5);
    for (let k = 0; k < 5; k++) await session.undo();
    for (const [i, t] of texts.entries()) expect(await wb.getCell('S', `A${i + 1}`), t).toMatchObject({ type: 'string', value: t });
    expect((await wb.getCell('S', 'A5')).type).toBe('empty');
    expect(session.editedCells).toBe(0);
    await session.redo();
    expect((await wb.getCell('S', 'A1')).value).toBe(7);
    expect(session.editedCells).toBe(1);
  });

  it('typing "1%" into a 0.00% cell keeps 0.00%; undo restores a format the edit changed', async () => {
    const session = await open(`<sheetData>${rows([cell('B1', 0.05, { s: 1 }), cell('C1', 2)])}</sheetData>`);
    const wb = session.workbook!;
    await session.setCell('S', 'B1', '1%');
    expect((await wb.getCell('S', 'B1')).formatted).toBe('1.00%');
    await session.undo();
    expect((await wb.getCell('S', 'B1')).formatted).toBe('5.00%');
    // General cell: "5%" makes it a percentage; undo makes it General again.
    await session.setCell('S', 'C1', '5%');
    expect((await wb.getCell('S', 'C1')).formatted).toBe('5%');
    await session.undo();
    expect(await wb.getCell('S', 'C1')).toMatchObject({ value: 2, formatted: '2' });
    expect(session.editedCells).toBe(0);
    await session.redo();
    expect((await wb.getCell('S', 'C1')).formatted).toBe('5%');
  });
});

describe('parity summary and agent tools report near-matches, array cells and caveats', () => {
  it('summary fields and get_parity_report / inspect_workbook text', async () => {
    // B1 is saved as 1/3 rounded at 1e-11 (a near-match); C1:C2 is an array formula.
    const body = `<sheetData>${rows([cell('A1', 1), cell('A2', 2), cell('B1', 0.33333333334, { f: 'A1/3' }), '<c r="C1"><f t="array" ref="C1:C2">A1:A2*2</f><v>2</v></c>', cell('C2', 4)])}</sheetData>`;
    const session = await open(body);
    const p = session.summary!.parity;
    expect(p.nearMatch).toBe(1);
    expect(p.counts.mismatch).toBe(1);
    expect(p.arrayCells).toBe(2);
    expect(p.caveats.length).toBeGreaterThan(0); // not saved by Excel
    expect(session.summary!.styles).toBe(true);
    const server = createWorkbookMcpServer(session, { onReport: () => {} });
    const [a, b] = InMemoryTransport.createLinkedPair();
    await server.connect(a);
    const client = new Client({ name: 't', version: '0' });
    await client.connect(b);
    const text = async (name: string) => ((await client.callTool({ name, arguments: {} })).content as { text: string }[])[0].text;
    const report = await text('get_parity_report');
    expect(report).toMatch(/^<workbook_data/);
    expect(report).toContain('mismatch=0 near-match=1');
    expect(report).toContain('including 2 array-formula cells');
    expect(report).toMatch(/"S"!B1 near-match/);
    expect(report).toContain('Caveats about the saved values');
    const inspect = await text('inspect_workbook');
    expect(inspect).toContain('1 near-match');
    expect(inspect).toContain('2 of them array-formula cells');
  });
});

describe('sheet-view CSS from workbook styles', () => {
  const table: WorkbookStyles = {
    styles: [{}, { fill: '#FFFF00', font: { bold: true, color: '#C00000', size: 14, name: 'Arial' }, hAlign: 'center', border: { bottom: { style: 'double', color: '#000000' } } }],
    dxfs: [{ fill: '#FFC7CE', font: { color: '#9C0006' } }, { font: { italic: true } }],
    defaultFont: { name: 'Calibri', size: 11, color: '#000000' },
    maxDigitWidthPx: 7,
  };
  const num = { ref: 'A1', type: 'number' as const, value: -5, formatted: '-5' };

  it('lays dxfs then the colour-scale fill over the cell style', () => {
    expect(effectiveStyle(table, 1, { ref: 'A1', dxfs: [0, 1] })).toMatchObject({ fill: '#FFC7CE', font: { bold: true, italic: true, color: '#9C0006', size: 14 } });
    expect(effectiveStyle(table, 1, { ref: 'A1', dxfs: [0], fill: '#63BE7B' }).fill).toBe('#63BE7B');
    expect(effectiveStyle(table, undefined, undefined)).toEqual({});
  });

  it('fonts, colours (number-format colour wins), alignment and borders', () => {
    const css = cellCss({ ...num, formatColor: '#FF0000' }, table.styles[1], undefined, { table, borders: table.styles[1].border }).style;
    expect(css).toMatchObject({ backgroundColor: '#FFFF00', color: '#FF0000', fontWeight: '700', fontSize: '18.67px', justifyContent: 'center', alignItems: 'flex-end' });
    expect(css.fontFamily).toMatch(/^"Arial"/);
    expect(css.boxShadow).toBe('inset 0px -1px 0 0 #000000, inset 0px -2px 0 0 #FFFF00, inset 0px -3px 0 0 #000000');
    expect(textAlign(num, {})).toBe('right');
    expect(textAlign({ ...num, type: 'string', value: 'x' }, {})).toBe('left');
    expect(textAlign({ ...num, type: 'boolean', value: true }, {})).toBe('center');
    expect(borderShadows({ right: { style: 'medium', color: '#111111' } })).toEqual(['inset -2px 0px 0 0 #111111']);
  });

  it('data bars and icons; value hidden when the rule says so', () => {
    const bar = cellCss(num, {}, { ref: 'A1', dataBar: { fraction: 0.5, color: '#638EC6', gradient: false, showValue: false } }, { table });
    expect(bar.style.backgroundSize).toBe('50.00% calc(100% - 4px)');
    expect(bar.hideText).toBe(true);
    expect(bar.style.color).toBe('transparent');
    const sets: Array<[string, number]> = [['3Arrows', 3], ['3ArrowsGray', 3], ['3Flags', 3], ['3TrafficLights1', 3], ['3TrafficLights2', 3], ['3Signs', 3], ['3Symbols', 3], ['3Symbols2', 3], ['4Arrows', 4], ['4ArrowsGray', 4], ['4RedToBlack', 4], ['4Rating', 4], ['4TrafficLights', 4], ['5Arrows', 5], ['5ArrowsGray', 5], ['5Rating', 5], ['5Quarters', 5]];
    for (const [set, n] of sets) {
      for (let i = 0; i < n; i++) expect(iconDataUri(set, i), `${set} ${i}`).toMatch(/^data:image\/svg\+xml,/);
      expect(iconDataUri(set, n)).toBeNull();
    }
    expect(iconDataUri('3Stars', 0)).toBeNull();
  });
});
