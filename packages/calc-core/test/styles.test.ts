/**
 * Formatting: style table, colours, geometry, tables and live conditional formats.
 * Every workbook here is SYNTHETIC, written as raw XML in this file; expected colours and
 * sizes are read off that XML (or Excel's documented palette), not from the reader.
 */
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';
import { afterAll, describe, expect, it } from 'vitest';
import type { Workbook } from '../src/contract.js';
import { createCalcCore } from '../src/index.js';
import { applyTint, colWidthToPx, DEFAULT_INDEXED } from '../src/xlsx/styles.js';
import { tempDir } from './helpers/paths.js';
import { buildRawXlsx, cell, rows, stylesXml, themeXml, type RawBook } from './helpers/raw-xlsx.js';

const core = createCalcCore();
const dir = tempDir();
const open: Workbook[] = [];
let n = 0;
async function load(book: RawBook): Promise<Workbook> {
  const file = join(dir, `styles-${n++}.xlsx`);
  writeFileSync(file, buildRawXlsx(book));
  const w = await core.loadWorkbook(file);
  open.push(w);
  return w;
}
afterAll(() => { for (const w of open) w.close(); });

/** Office 2013-2022 theme colours, in theme1.xml order. */
const OFFICE = ['000000', 'FFFFFF', '44546A', 'E7E6E6', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];
/** A custom theme so theme lookups cannot pass by coincidence with built-in defaults. */
const CUSTOM = ['101010', 'FAFAF0', '203040', 'E0E0D0', '1F77B4', 'FF7F0E', '2CA02C', 'D62728', '9467BD', '8C564B', '0000EE', '551A8B'];

const BASE_FONTS = '<fonts count="1"><font><sz val="11"/><color theme="1"/><name val="Calibri"/></font></fonts>';
const BASE_FILLS = '<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>';
const NO_BORDER = '<border><left/><right/><top/><bottom/><diagonal/></border>';
const STYLE_XFS = '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>';

describe('colours', () => {
  it('applies Excel tints: exact on the palette values it reproduces, within 2/255 elsewhere', () => {
    // Excel's colour picker values for the Office theme (accent 1 #4472C4, white, black, ...).
    const exact: Array<[string, number, string]> = [
      ['#4472C4', 0.7999816888943144, '#D9E1F2'], ['#4472C4', 0.5999938962981048, '#B4C6E7'], ['#4472C4', 0.3999755851924192, '#8EA9DB'],
      ['#4472C4', -0.249977111117893, '#305496'], ['#4472C4', -0.499984740745262, '#203764'], ['#ED7D31', -0.249977111117893, '#C65911'],
      ['#5B9BD5', 0.7999816888943144, '#DDEBF7'], ['#A5A5A5', 0.7999816888943144, '#EDEDED'], ['#44546A', 0.7999816888943144, '#D6DCE4'],
      ['#E7E6E6', -0.249977111117893, '#AEAAAA'], ['#FFFFFF', -0.1499984740745262, '#D9D9D9'], ['#FFFFFF', -0.0499893185216834, '#F2F2F2'],
      ['#000000', 0.499984740745262, '#7F7F7F'], ['#000000', 0.34998626667073579, '#595959'],
    ];
    for (const [c, t, want] of exact) expect(applyTint(c, t), `${c} tint ${t}`).toBe(want);
    const near: Array<[string, number, string]> = [
      ['#ED7D31', 0.7999816888943144, '#FCE4D6'], ['#ED7D31', 0.5999938962981048, '#F8CBAD'], ['#70AD47', 0.7999816888943144, '#E2EFDA'], ['#FFC000', 0.7999816888943144, '#FFF2CC'],
    ];
    const ch = (h: string, i: number) => parseInt(h.slice(1 + 2 * i, 3 + 2 * i), 16);
    for (const [c, t, want] of near) {
      const got = applyTint(c, t);
      for (let i = 0; i < 3; i++) expect(Math.abs(ch(got, i) - ch(want, i)), `${c} tint ${t}: ${got} vs ${want}`).toBeLessThanOrEqual(2);
    }
    expect(applyTint('#4472C4', 0)).toBe('#4472C4');
  });

  it('resolves theme colours (styles.xml index order lt1, dk1, lt2, dk2, accents), tints, indexed and ARGB colours', async () => {
    const fills = [
      '<fill><patternFill patternType="solid"><fgColor theme="4"/><bgColor indexed="64"/></patternFill></fill>', // 2: accent1
      '<fill><patternFill patternType="solid"><fgColor theme="0" tint="-0.14999847407452621"/></patternFill></fill>', // 3: lt1 darker 15%
      '<fill><patternFill patternType="solid"><fgColor indexed="42"/><bgColor indexed="64"/></patternFill></fill>', // 4: palette 42
      '<fill><patternFill patternType="solid"><fgColor rgb="80ABCDEF"/></patternFill></fill>', // 5: ARGB, alpha ignored
      '<fill><patternFill patternType="solid"><fgColor theme="2"/></patternFill></fill>', // 6: lt2
    ];
    const fonts = '<fonts count="4"><font><sz val="11"/><color theme="1"/><name val="Calibri"/></font><font><b/><i/><u/><strike/><sz val="14"/><color theme="3"/><name val="Arial"/></font><font><sz val="9"/><color indexed="10"/><name val="Geneva"/></font><font><u val="double"/><sz val="11"/><color rgb="FF00B050"/><name val="Calibri"/></font></fonts>';
    const xfs = ['<xf fontId="0" fillId="0" borderId="0"/>', ...fills.map((_, i) => `<xf fontId="0" fillId="${i + 2}" borderId="0" applyFill="1"/>`), '<xf fontId="1" fillId="0" borderId="0"/>', '<xf fontId="2" fillId="0" borderId="0"/>', '<xf fontId="3" fillId="0" borderId="0"/>'];
    const wb = await load({
      theme: themeXml(CUSTOM),
      styles: stylesXml(`${fonts}<fills count="${fills.length + 2}">${BASE_FILLS}${fills.join('')}</fills><borders count="1">${NO_BORDER}</borders>${STYLE_XFS}<cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs>`),
      sheets: [{ name: 'S', body: `<sheetData>${rows([1, 2, 3, 4, 5, 6, 7, 8].map((s, i) => cell(`A${i + 1}`, i, { s })))}</sheetData>` }],
    });
    const st = wb.workbookStyles!();
    const ids = wb.getStyles!('S', 'A1:A8').ids.map((r) => r[0]!);
    const s = (i: number) => st.styles[ids[i]!]!;
    expect(s(0).fill).toBe('#1F77B4'); // theme 4 = accent1 of the custom theme
    expect(s(1).fill).toBe(applyTint('#FAFAF0', -0.14999847407452621)); // theme 0 = lt1 (FAFAF0), tinted
    expect(s(2).fill).toBe('#CCFFCC'); // Excel default palette index 42
    expect(s(3).fill).toBe('#ABCDEF');
    expect(s(4).fill).toBe('#E0E0D0'); // theme 2 = lt2
    expect(s(5).font).toMatchObject({ name: 'Arial', size: 14, bold: true, italic: true, underline: 'single', strike: true, color: '#203040' }); // theme 3 = dk2
    expect(s(6).font).toMatchObject({ name: 'Geneva', size: 9, color: '#FF0000' }); // indexed 10 = red
    expect(s(7).font).toMatchObject({ underline: 'double', color: '#00B050' });
    expect(st.styles[0]!.font?.color).toBe('#101010'); // theme 1 = dk1 (sysClr lastClr)
    expect(st.defaultFont).toEqual({ name: 'Calibri', size: 11, color: '#101010' });
  });

  it('uses the file\'s own <indexedColors> palette when present', async () => {
    const custom = Array.from({ length: 64 }, (_, i) => (i === 42 ? 'FF123456' : `FF${DEFAULT_INDEXED[i]!.slice(1)}`));
    const wb = await load({
      styles: stylesXml(`<colors><indexedColors>${custom.map((c) => `<rgbColor rgb="${c}"/>`).join('')}</indexedColors></colors>${BASE_FONTS}<fills count="3">${BASE_FILLS}<fill><patternFill patternType="solid"><fgColor indexed="42"/></patternFill></fill></fills><borders count="1">${NO_BORDER}</borders>${STYLE_XFS}<cellXfs count="2"><xf fontId="0" fillId="0" borderId="0"/><xf fontId="0" fillId="2" borderId="0"/></cellXfs>`),
      sheets: [{ name: 'S', body: `<sheetData>${rows([cell('A1', 1, { s: 1 })])}</sheetData>` }],
    });
    expect(wb.workbookStyles!().styles[wb.getStyles!('S', 'A1').ids[0]![0]!]!.fill).toBe('#123456');
  });

  it('reads borders per side, alignment, wrap and indent; pattern fills become one blended colour and are reported', async () => {
    const borders = `<border><left style="thin"><color rgb="FFFF0000"/></left><right style="medium"><color theme="4"/></right><top style="double"><color indexed="12"/></top><bottom style="dashed"/><diagonal/></border>`;
    const wb = await load({
      theme: themeXml(OFFICE),
      styles: stylesXml(`${BASE_FONTS}<fills count="3">${BASE_FILLS}<fill><patternFill patternType="mediumGray"><fgColor rgb="FF000000"/><bgColor rgb="FFFFFFFF"/></patternFill></fill></fills><borders count="2">${NO_BORDER}${borders}</borders>${STYLE_XFS}<cellXfs count="3"><xf fontId="0" fillId="0" borderId="0"/><xf fontId="0" fillId="0" borderId="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1" indent="2"/></xf><xf fontId="0" fillId="2" borderId="0"/></cellXfs>`),
      sheets: [{ name: 'S', body: `<sheetData>${rows([cell('A1', 1, { s: 1 }), cell('B1', 2, { s: 2 })])}</sheetData>` }],
    });
    const st = wb.workbookStyles!();
    const [a, b] = wb.getStyles!('S', 'A1:B1').ids[0]!.map((i) => st.styles[i]!);
    expect(a!.border).toEqual({ left: { style: 'thin', color: '#FF0000' }, right: { style: 'medium', color: '#4472C4' }, top: { style: 'double', color: '#0000FF' }, bottom: { style: 'dashed', color: '#000000' } });
    expect(a).toMatchObject({ hAlign: 'center', vAlign: 'top', wrap: true, indent: 2 });
    expect(b!.fill).toBe('#808080'); // 50% black over white
    expect(wb.formattingIssues!().map((i) => i.reason).join('\n')).toMatch(/pattern or gradient fill/);
  });
});

describe('number-format colours', () => {
  it('reports the colour a format section gives a value ([Red] negatives, [Color10])', async () => {
    const styles = stylesXml(`<numFmts count="2"><numFmt numFmtId="164" formatCode="#,##0;[Red]-#,##0"/><numFmt numFmtId="165" formatCode="[Color10]0.0"/></numFmts>${BASE_FONTS}<fills count="2">${BASE_FILLS}</fills><borders count="1">${NO_BORDER}</borders>${STYLE_XFS}<cellXfs count="3"><xf fontId="0" fillId="0" borderId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/><xf numFmtId="165" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/></cellXfs>`);
    const wb = await load({ styles, sheets: [{ name: 'F', body: `<sheetData>${rows([cell('A1', -1500, { s: 1 }), cell('A2', 1500, { s: 1 }), cell('A3', 2, { s: 2 }), cell('A4', -3)])}</sheetData>` }] });
    expect(wb.getCell('F', 'A1')).toMatchObject({ formatted: '-1,500', formatColor: '#FF0000' });
    expect(wb.getCell('F', 'A2').formatColor).toBeUndefined();
    expect(wb.getCell('F', 'A3')).toMatchObject({ formatted: '2.0', formatColor: '#008000' }); // Excel 56-colour palette entry 10
    expect(wb.getCell('F', 'A4').formatColor).toBeUndefined();
  });
});

describe('geometry and layout', () => {
  it('converts column widths and row heights by Excel\'s rules for the default font', () => {
    // Stored widths include Excel's 5 px padding: 8.43 characters is stored as 9.140625, 20 as 20.7109375.
    expect(colWidthToPx(9.140625, 7)).toBe(64);
    expect(colWidthToPx(20.7109375, 7)).toBe(145);
    expect(colWidthToPx(0, 7)).toBe(0);
  });

  it('reports widths, heights, hidden rows/columns, merges, frozen panes, gridlines and tab colour', async () => {
    const body = `<sheetPr><tabColor rgb="FF00B0F0"/></sheetPr><sheetViews><sheetView showGridLines="0" workbookViewId="0"><pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="1" width="20.7109375" customWidth="1"/><col min="2" max="3" width="9.140625" hidden="1"/></cols><sheetData><row r="1" ht="30" customHeight="1">${cell('A1', 'Title')}</row><row r="4" hidden="1">${cell('A4', 4)}</row><row r="5" ht="12.75" customHeight="1">${cell('A5', 5)}</row></sheetData><mergeCells count="2"><mergeCell ref="A1:D2"/><mergeCell ref="F7:F9"/></mergeCells>`;
    const wb = await load({ theme: themeXml(OFFICE), styles: stylesXml(`${BASE_FONTS}<fills count="2">${BASE_FILLS}</fills><borders count="1">${NO_BORDER}</borders>${STYLE_XFS}<cellXfs count="1"><xf fontId="0" fillId="0" borderId="0"/></cellXfs>`), sheets: [{ name: 'L', body }] });
    const l = wb.sheetLayout!('L');
    expect(l.defaultColWidthPx).toBe(64);
    expect(l.defaultRowHeightPx).toBe(20);
    expect(l.colWidths).toEqual([[1, 1, 145], [2, 3, 64]]);
    expect(l.hiddenCols).toEqual([[2, 3]]);
    expect(l.rowHeights).toEqual([[1, 40], [5, 17]]);
    expect(l.hiddenRows).toEqual([4]);
    expect(l.merges).toEqual(['A1:D2', 'F7:F9']);
    expect([l.frozenRows, l.frozenCols]).toEqual([2, 1]);
    expect(l.showGridLines).toBe(false);
    expect(l.tabColor).toBe('#00B0F0');
  });

  it('uses row and column default styles for cells that are not written, and the cell\'s own style otherwise', async () => {
    const fills = '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FF00FF00"/></patternFill></fill>';
    const wb = await load({
      styles: stylesXml(`${BASE_FONTS}<fills count="4">${BASE_FILLS}${fills}</fills><borders count="1">${NO_BORDER}</borders>${STYLE_XFS}<cellXfs count="3"><xf fontId="0" fillId="0" borderId="0"/><xf fontId="0" fillId="2" borderId="0"/><xf fontId="0" fillId="3" borderId="0"/></cellXfs>`),
      sheets: [{ name: 'S', body: `<cols><col min="3" max="3" width="9" style="2"/></cols><sheetData><row r="2" s="1" customFormat="1">${cell('A2', 1)}</row><row r="3">${cell('A3', 1)}</row></sheetData>` }],
    });
    const st = wb.workbookStyles!();
    const fill = (r: string) => st.styles[wb.getStyles!('S', r).ids[0]![0]!]!.fill;
    expect(fill('B2')).toBe('#FFFF00'); // row 2 default style
    expect(fill('A2')).toBeUndefined(); // written cell without s: style 0
    expect(fill('C5')).toBe('#00FF00'); // column C default style
    expect(fill('C2')).toBe('#FFFF00'); // row style wins over column style for unwritten cells
    expect(fill('D5')).toBeUndefined();
  });

  it('applies built-in table styles (TableStyleMedium2 header and bands) and reports unreproduced ones', async () => {
    const table = (name: string, ref: string, style: string) =>
      `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="${name === 'T1' ? 1 : 2}" name="${name}" displayName="${name}" ref="${ref}" headerRowCount="1"><autoFilter ref="${ref}"/><tableColumns count="2"><tableColumn id="1" name="K"/><tableColumn id="2" name="V"/></tableColumns><tableStyleInfo name="${style}" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`;
    const data = [cell('A1', 'K'), cell('B1', 'V'), ...[2, 3, 4, 5].flatMap((r) => [cell(`A${r}`, `k${r}`), cell(`B${r}`, r)]), cell('D1', 'K'), cell('E1', 'V'), cell('D2', 'x'), cell('E2', 1)];
    const wb = await load({
      theme: themeXml(OFFICE),
      styles: stylesXml(`${BASE_FONTS}<fills count="2">${BASE_FILLS}</fills><borders count="1">${NO_BORDER}</borders>${STYLE_XFS}<cellXfs count="1"><xf fontId="0" fillId="0" borderId="0"/></cellXfs>`),
      sheets: [{ name: 'T', body: `<sheetData>${rows(data)}</sheetData>`, tables: [table('T1', 'A1:B5', 'TableStyleMedium2'), table('T2', 'D1:E2', 'TableStyleDark3')] }],
    });
    const res = wb.getStyles!('T', 'A1:B5');
    const st = wb.workbookStyles!();
    for (const [id, style] of res.added ?? []) st.styles[id] = style;
    const at = (r: number, c: number) => st.styles[res.ids[r]![c]!]!;
    expect(at(0, 0).fill).toBe('#4472C4'); // header: accent 1
    expect(at(0, 0).font).toMatchObject({ bold: true, color: '#FFFFFF' });
    expect(at(1, 1).fill).toBe('#D9E1F2'); // first band: accent 1, lighter 80%
    expect(at(2, 1).fill).toBeUndefined(); // second band
    expect(at(3, 0).fill).toBe('#D9E1F2');
    expect(wb.formattingIssues!().some((i) => i.what === 'table style TableStyleDark3' && i.range === 'D1:E2')).toBe(true);
    const dark = wb.getStyles!('T', 'D1');
    for (const [id, style] of dark.added ?? []) st.styles[id] = style;
    expect(st.styles[dark.ids[0]![0]!]!.font?.bold).toBe(true);
  });
});

// ---------------------------------------------------------------- conditional formats
const DXFS = '<dxfs count="3"><dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf><dxf><fill><patternFill><bgColor rgb="FFC6EFCE"/></patternFill></fill></dxf><dxf><font><i/></font></dxf></dxfs>';
const CF_STYLES = stylesXml(`${BASE_FONTS}<fills count="2">${BASE_FILLS}</fills><borders count="1">${NO_BORDER}</borders>${STYLE_XFS}<cellXfs count="1"><xf fontId="0" fillId="0" borderId="0"/></cellXfs>${DXFS}`);

async function cfBook(values: Array<number | string>, cf: string, extra: string[] = []) {
  const cells = values.map((v, i) => cell(`A${i + 1}`, v));
  return load({ theme: themeXml(OFFICE), styles: CF_STYLES, sheets: [{ name: 'C', body: `<sheetData>${rows([...cells, ...extra])}</sheetData>${cf}` }] });
}
const cfAt = (wb: Workbook, range = 'A1:A10') => new Map(wb.getStyles!('C', range).conditional.map((c) => [c.ref, c]));

describe('conditional formats (evaluated live)', () => {
  it('cell-value rules (greater than, between) with dxf styles; updates after an edit', async () => {
    const wb = await cfBook([5, 15, 25, 35], '<conditionalFormatting sqref="A1:A4"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>20</formula></cfRule><cfRule type="cellIs" dxfId="1" priority="2" operator="between"><formula>30</formula><formula>10</formula></cfRule></conditionalFormatting>');
    let m = cfAt(wb, 'A1:A4');
    expect(m.get('A1')).toBeUndefined();
    expect(m.get('A2')?.dxfs).toEqual([1]); // between 10 and 30 (bounds given high-low)
    expect(m.get('A3')?.dxfs).toEqual([1, 0]); // both; priority 1 (dxf 0) laid last
    expect(m.get('A4')?.dxfs).toEqual([0]);
    const st = wb.workbookStyles!();
    expect(st.dxfs[0]).toEqual({ font: { bold: true, color: '#9C0006' }, fill: '#FFC7CE' });
    expect(st.dxfs[1]).toEqual({ fill: '#C6EFCE' });
    wb.setCell('C', 'A1', '50');
    m = cfAt(wb, 'A1:A4');
    expect(m.get('A1')?.dxfs).toEqual([0]);
  });

  it('formula rules use relative references per cell and recalculate with the workbook', async () => {
    // B holds a threshold; rule on A1:A4 is "=A1>$B$1" (relative row, absolute threshold).
    const wb = await cfBook([1, 2, 3, 4], '<conditionalFormatting sqref="A1:A4"><cfRule type="expression" dxfId="1" priority="1"><formula>A1&gt;$B$1</formula></cfRule></conditionalFormatting>', [cell('B1', 2)]);
    expect([...cfAt(wb, 'A1:A4').keys()]).toEqual(['A3', 'A4']);
    wb.setCell('C', 'B1', '0');
    expect([...cfAt(wb, 'A1:A4').keys()]).toEqual(['A1', 'A2', 'A3', 'A4']);
    // The scratch formulas do not show up as sheets, change the sheet's used range or touch parity.
    expect(wb.getSheets().map((s) => s.name)).toEqual(['C']);
    expect(wb.getSheets()[0]!.usedRange).toBe('A1:B4');
  });

  it('stopIfTrue stops lower-priority rules', async () => {
    const wb = await cfBook([5, 50], '<conditionalFormatting sqref="A1:A2"><cfRule type="cellIs" dxfId="0" priority="1" stopIfTrue="1" operator="greaterThan"><formula>10</formula></cfRule><cfRule type="cellIs" dxfId="2" priority="2" operator="greaterThan"><formula>0</formula></cfRule></conditionalFormatting>');
    const m = cfAt(wb, 'A1:A2');
    expect(m.get('A1')?.dxfs).toEqual([2]);
    expect(m.get('A2')?.dxfs).toEqual([0]);
  });

  it('text, blanks and errors rules', async () => {
    const wb = await cfBook(['apple pie', 'banana', 'Pineapple', ''], '<conditionalFormatting sqref="A1:A4"><cfRule type="containsText" dxfId="0" priority="1" operator="containsText" text="apple"><formula>NOT(ISERROR(SEARCH("apple",A1)))</formula></cfRule><cfRule type="beginsWith" dxfId="2" priority="2" operator="beginsWith" text="ban"><formula>LEFT(A1,LEN("ban"))="ban"</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="B1:B2"><cfRule type="containsErrors" dxfId="1" priority="3"><formula>ISERROR(B1)</formula></cfRule><cfRule type="containsBlanks" dxfId="2" priority="4"><formula>LEN(TRIM(B1))=0</formula></cfRule></conditionalFormatting>', ['<c r="B1" t="e"><f>1/0</f><v>#DIV/0!</v></c>']);
    const m = cfAt(wb, 'A1:B4');
    expect(m.get('A1')?.dxfs).toEqual([0]);
    expect(m.get('A2')?.dxfs).toEqual([2]);
    expect(m.get('A3')?.dxfs).toEqual([0]); // SEARCH is case-insensitive
    expect(m.get('B1')?.dxfs).toEqual([1]);
    expect(m.get('B2')?.dxfs).toEqual([2]);
  });

  it('top/bottom (with ties and percent), above/below average, duplicates and unique values', async () => {
    const vals = [10, 20, 30, 30, 40, 50];
    const top = await cfBook(vals, '<conditionalFormatting sqref="A1:A6"><cfRule type="top10" dxfId="0" priority="1" rank="2"/><cfRule type="top10" dxfId="1" priority="2" rank="34" percent="1" bottom="1"/></conditionalFormatting>');
    const t = cfAt(top, 'A1:A6');
    expect(t.get('A6')?.dxfs).toEqual([0]);
    expect(t.get('A5')?.dxfs).toEqual([0]);
    expect(t.get('A4')).toBeUndefined();
    // bottom 34% of 6 values = floor(2.04) = 2 values: 10 and 20
    expect(t.get('A1')?.dxfs).toEqual([1]);
    expect(t.get('A2')?.dxfs).toEqual([1]);
    const avg = await cfBook(vals, '<conditionalFormatting sqref="A1:A6"><cfRule type="aboveAverage" dxfId="0" priority="1"/><cfRule type="aboveAverage" dxfId="1" priority="2" aboveAverage="0" equalAverage="1"/></conditionalFormatting>');
    // average = 30
    const a = cfAt(avg, 'A1:A6');
    expect([...a.entries()].filter(([, v]) => v.dxfs?.includes(0)).map(([k]) => k)).toEqual(['A5', 'A6']);
    expect([...a.entries()].filter(([, v]) => v.dxfs?.includes(1)).map(([k]) => k)).toEqual(['A1', 'A2', 'A3', 'A4']);
    const dup = await cfBook(['x', 'X', 'y', 3, 3, 4], '<conditionalFormatting sqref="A1:A6"><cfRule type="duplicateValues" dxfId="0" priority="1"/><cfRule type="uniqueValues" dxfId="1" priority="2"/></conditionalFormatting>');
    const d = cfAt(dup, 'A1:A6');
    expect(['A1', 'A2', 'A4', 'A5'].map((r) => d.get(r)?.dxfs)).toEqual([[0], [0], [0], [0]]);
    expect(['A3', 'A6'].map((r) => d.get(r)?.dxfs)).toEqual([[1], [1]]);
    dup.setCell('C', 'A2', 'z');
    expect(cfAt(dup, 'A1:A6').get('A1')?.dxfs).toEqual([1]);
  });

  it('two- and three-colour scales interpolate linearly in RGB', async () => {
    const wb = await cfBook([0, 50, 100, 25], '<conditionalFormatting sqref="A1:A4"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFF8696B"/><color rgb="FF63BE7B"/></colorScale></cfRule></conditionalFormatting><conditionalFormatting sqref="B1:B3"><cfRule type="colorScale" priority="2"><colorScale><cfvo type="num" val="0"/><cfvo type="percentile" val="50"/><cfvo type="num" val="10"/><color rgb="FF000000"/><color rgb="FF808080"/><color rgb="FFFFFFFF"/></colorScale></cfRule></conditionalFormatting>', [cell('B1', 0), cell('B2', 5), cell('B3', 10)]);
    const lerp = (a: string, b: string, t: number) => '#' + [0, 1, 2].map((i) => Math.round(parseInt(a.slice(1 + 2 * i, 3 + 2 * i), 16) + (parseInt(b.slice(1 + 2 * i, 3 + 2 * i), 16) - parseInt(a.slice(1 + 2 * i, 3 + 2 * i), 16)) * t).toString(16).padStart(2, '0').toUpperCase()).join('');
    const m = cfAt(wb, 'A1:B4');
    expect(m.get('A1')?.fill).toBe('#F8696B');
    expect(m.get('A3')?.fill).toBe('#63BE7B');
    expect(m.get('A2')?.fill).toBe(lerp('#F8696B', '#63BE7B', 0.5));
    expect(m.get('A4')?.fill).toBe(lerp('#F8696B', '#63BE7B', 0.25));
    expect(m.get('B2')?.fill).toBe('#808080');
    expect(m.get('B3')?.fill).toBe('#FFFFFF');
  });

  it('a colour scale yields only to a higher-priority rule whose style sets a fill', async () => {
    // dxf 2 is italic only, dxf 1 fills green.
    const wb = await cfBook([0, 10, 20], '<conditionalFormatting sqref="A1:A3"><cfRule type="cellIs" dxfId="2" priority="1" operator="equal"><formula>0</formula></cfRule><cfRule type="cellIs" dxfId="1" priority="2" operator="equal"><formula>20</formula></cfRule><cfRule type="colorScale" priority="3"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FF000000"/><color rgb="FFFFFFFF"/></colorScale></cfRule></conditionalFormatting><conditionalFormatting sqref="A2"><cfRule type="cellIs" dxfId="1" priority="9" operator="equal"><formula>10</formula></cfRule></conditionalFormatting>');
    const m = cfAt(wb, 'A1:A3');
    expect(m.get('A1')).toEqual({ ref: 'A1', dxfs: [2], fill: '#000000' }); // italic dxf has no fill: scale shows
    expect(m.get('A3')).toEqual({ ref: 'A3', dxfs: [1] }); // green dxf outranks the scale
    expect(m.get('A2')).toEqual({ ref: 'A2', dxfs: [1], fill: '#808080' }); // scale outranks the green dxf and is laid last
  });

  it('data bars (Excel 2007 lengths 10%..90%) and icon sets (percent thresholds, reverse)', async () => {
    const wb = await cfBook([0, 50, 100], '<conditionalFormatting sqref="A1:A3"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting><conditionalFormatting sqref="B1:B3"><cfRule type="iconSet" priority="2"><iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule></conditionalFormatting><conditionalFormatting sqref="C1:C3"><cfRule type="iconSet" priority="3"><iconSet iconSet="3TrafficLights1" reverse="1" showValue="0"><cfvo type="percent" val="0"/><cfvo type="num" val="2"/><cfvo type="num" val="3"/></iconSet></cfRule></conditionalFormatting>', [cell('B1', 0), cell('B2', 50), cell('B3', 100), cell('C1', 1), cell('C2', 2), cell('C3', 3)]);
    const m = cfAt(wb, 'A1:C3');
    expect(m.get('A1')?.dataBar).toEqual({ fraction: 0.1, color: '#638EC6', gradient: true, showValue: true });
    expect(m.get('A2')?.dataBar?.fraction).toBeCloseTo(0.5, 12);
    expect(m.get('A3')?.dataBar?.fraction).toBeCloseTo(0.9, 12);
    expect(['B1', 'B2', 'B3'].map((r) => m.get(r)?.icon)).toEqual([0, 1, 2].map((index) => ({ set: '3Arrows', index, showValue: true })));
    expect(['C1', 'C2', 'C3'].map((r) => m.get(r)?.icon?.index)).toEqual([2, 1, 0]);
    expect(m.get('C1')?.icon?.showValue).toBe(false);
  });

  it('reports rules it does not reproduce and skips rules whose formula the engine cannot evaluate', async () => {
    const wb = await cfBook([1, 2], '<conditionalFormatting sqref="A1:A2"><cfRule type="aboveAverage" dxfId="0" priority="1" stdDev="1"/><cfRule type="expression" dxfId="1" priority="2"><formula>GETPIVOTDATA("x",A1)&gt;0</formula></cfRule><cfRule type="iconSet" priority="3"><iconSet iconSet="3Stars"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule></conditionalFormatting>');
    expect(cfAt(wb, 'A1:A2').size).toBe(0);
    const issues = wb.formattingIssues!().filter((i) => i.what.startsWith('conditional format'));
    expect(issues.map((i) => `${i.what}: ${i.reason}`)).toEqual([
      'conditional format: aboveAverage: above/below average by standard deviations is not reproduced',
      'conditional format: expression: skipped: its formula uses GETPIVOTDATA, which the engine does not evaluate',
      'conditional format: iconSet: icon set "3Stars" is not a standard icon set',
    ]);
  });
});

describe('formatting does not disturb the workbook', () => {
  it('parity, edits and saveAs are unaffected by conditional-format formulas', async () => {
    const cells = [cell('A1', 2), cell('A2', 3), cell('A3', 6, { f: 'A1*A2' })];
    const wb = await load({ styles: CF_STYLES, sheets: [{ name: 'C', body: `<sheetData>${rows(cells)}</sheetData><conditionalFormatting sqref="A1:A3"><cfRule type="expression" dxfId="0" priority="1"><formula>A1&gt;2</formula></cfRule></conditionalFormatting>` }] });
    const before = wb.parityReport();
    expect(cfAt(wb, 'A1:A3').size).toBe(2);
    expect(wb.parityReport()).toEqual(before);
    expect(before.counts.match).toBe(1);
    const res = wb.setCell('C', 'A1', '10');
    expect(res.changed.map((a) => `${a.sheet}!${a.ref}`)).toEqual(['C!A1', 'C!A3']);
    const out = join(dir, 'saved.xlsx');
    wb.saveAs(out);
    const parts = Object.keys(unzipSync(readFileSync(out)));
    const wbXml = strFromU8(unzipSync(readFileSync(out))['xl/workbook.xml']!);
    expect(wbXml).not.toContain('__calccore');
    expect(parts.filter((p) => p.startsWith('xl/worksheets/sheet'))).toHaveLength(1);
    // Conditional formats still evaluate after saving.
    expect(cfAt(wb, 'A1:A3').size).toBe(3);
  });
});

describe('undo state keeps the number format', () => {
  it('typing "1%" into a 0.00% cell keeps 0.00%; restoreCellState puts back a format the edit changed', async () => {
    const styles = stylesXml(`<numFmts count="1"><numFmt numFmtId="164" formatCode="0.000"/></numFmts>${BASE_FONTS}<fills count="2">${BASE_FILLS}</fills><borders count="1">${NO_BORDER}</borders>${STYLE_XFS}<cellXfs count="3"><xf fontId="0" fillId="0" borderId="0"/><xf numFmtId="10" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/></cellXfs>`);
    const wb = await load({ styles, sheets: [{ name: 'N', body: `<sheetData>${rows([cell('A1', 0.05, { s: 1 }), cell('A2', 1.5, { s: 2 })])}</sheetData>` }] });
    expect(wb.getCell('N', 'A1').formatted).toBe('5.00%');
    wb.setCell('N', 'A1', '1%');
    expect(wb.getCell('N', 'A1').formatted).toBe('1.00%');
    const st = wb.getCellState!('N', 'A2');
    expect(st).toEqual({ kind: 'number', value: 1.5, numberFormat: '0.000' });
    wb.setCell('N', 'A2', '7%');
    expect(wb.getCell('N', 'A2').formatted).toBe('7%');
    wb.restoreCellState!('N', 'A2', st);
    expect(wb.getCell('N', 'A2')).toMatchObject({ value: 1.5, formatted: '1.500' });
    // A General cell: typing "5%" makes it a percent cell; restoring the captured state makes it General again.
    const g = wb.getCellState!('N', 'B1');
    wb.setCell('N', 'B1', '5%');
    expect(wb.getCell('N', 'B1').formatted).toBe('5%');
    wb.restoreCellState!('N', 'B1', g);
    wb.setCell('N', 'B1', '0.25');
    expect(wb.getCell('N', 'B1').formatted).toBe('0.25');
  });
});
