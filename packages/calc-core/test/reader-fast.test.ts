/**
 * The byte scanner (default) must read exactly what the general XML tree parser reads,
 * for every workbook in fixtures/ and for hand-written edge cases.
 */
import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { readXlsxBytes, type RawWorkbook } from '../src/xlsx/reader.js';

const fixtures = join(import.meta.dirname, '..', '..', '..', 'fixtures');

function allWorkbooks(dir: string, out: string[] = []): string[] {
  for (const n of readdirSync(dir)) {
    const p = join(dir, n);
    if (statSync(p).isDirectory()) allWorkbooks(p, out);
    else if (/\.xls[xm]$/i.test(n)) out.push(p);
  }
  return out;
}

const plain = (wb: RawWorkbook) => wb.sheets.map((s) => ({ ...s, cells: [...s.cells.entries()], layout: { ...s.layout, rows: [...s.layout.rows.entries()] } }));

function sheetXlsx(sheetXml: string): Uint8Array {
  return zipSync({
    '[Content_Types].xml': strToU8('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'),
    '_rels/.rels': strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'),
    'xl/workbook.xml': strToU8('<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>'),
    'xl/_rels/workbook.xml.rels': strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>'),
    'xl/sharedStrings.xml': strToU8('<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>zero</t></si><si><r><t>o</t></r><r><t>ne</t></r></si></sst>'),
    'xl/worksheets/sheet1.xml': strToU8(sheetXml),
  });
}
const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';

describe('byte scanner agrees with the tree parser', () => {
  const files = allWorkbooks(fixtures);
  it('finds the fixture workbooks', () => expect(files.length).toBeGreaterThan(20));
  for (const f of files) {
    it(f.slice(fixtures.length + 1), () => {
      const bytes = new Uint8Array(readFileSync(f));
      let dom: RawWorkbook;
      try {
        dom = readXlsxBytes(bytes, f, { dom: true });
      } catch (e) {
        expect(() => readXlsxBytes(bytes, f)).toThrow((e as Error).message);
        return;
      }
      expect(plain(readXlsxBytes(bytes, f))).toEqual(plain(dom));
    });
  }

  const cases: Record<string, string> = {
    'value kinds, entities and inline strings': `<worksheet ${NS}><dimension ref="A1:H3"/><sheetData>
      <row r="1" ht="20" customFormat="1" s="2"><c r="A1"><v>1.5</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="str"><f>A1&amp;"x&gt;y"</f><v>a &amp; b_x000D_</v></c><c r="D1" t="b"><v>1</v></c><c r="E1" t="e"><v>#DIV/0!</v></c><c r="F1" t="d"><v>2024-03-01T12:00:00</v></c><c r="G1" t="inlineStr"><is><r><t>ri</t></r><r><t xml:space="preserve">ch &lt;</t></r><rPh><t>no</t></rPh></is></c><c r="H1" t="n" s="3"><v> 7 </v></c></row>
      <row><c><v>1</v></c><c t="inlineStr"><is><t>é ünï 日本</t></is></c><c s="1"/><c r="E2" t="str"><v></v></c><c r="F2"><v/></c><c r="G2" t="inlineStr"><v>plain</v></c></row>
      <row r="5" hidden="1"/><row r="6"><c r='$b$6' t='s' ><v>0</v></c><c r="ZZ6" cm="1"><f t="array" ref="ZZ6:ZZ7">A1:A2*2</f><v>3</v></c></row><row r="7"><c r="ZZ7"><v>4</v></c></row>
    </sheetData><mergeCells><mergeCell ref="A1:B1"/></mergeCells></worksheet>`,
    'shared formulas, data tables and orphans': `<worksheet ${NS}><sheetData>
      <row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="0">B1*$C$1+Sheet2!D1</f><v>1</v></c><c r="D1"><f t="shared" si="9"/><v>5</v></c></row>
      <row r="2"><c r="A2"><f t="shared" si="0"/><v>2</v></c><c r="F2"><f t="dataTable" ref="F2:G3" dt2D="1" dtr="1" r1="B1" r2="B2"/><v>1</v></c><c r="G2"><v>2</v></c></row>
      <row r="3"><c r="A3"><f t="shared" si="0"></f><v>3</v></c><c r="F3"><v>3</v></c><c r="G3"><v>4</v></c></row>
    </sheetData></worksheet>`,
    'attribute value containing >': `<worksheet ${NS}><sheetData><row r="1" spans="1:2" x="a>b"><c r="A1"><f aca="a>b">1+1</f><v>2</v></c></row></sheetData></worksheet>`,
    'comment among the cells (tree parser takes over)': `<worksheet ${NS}><sheetData><row r="1"><!-- note --><c r="A1"><v>2</v></c></row></sheetData></worksheet>`,
    'unknown element inside a cell (tree parser takes over)': `<worksheet ${NS}><sheetData><row r="1"><c r="A1"><v>2</v><extLst><ext><v>9</v></ext></extLst></c></row></sheetData></worksheet>`,
    'prefixed element names (tree parser takes over)': `<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData><x:row r="1"><x:c r="A1"><x:f>1+1</x:f><x:v>2</x:v></x:c></x:row></x:sheetData></x:worksheet>`,
    'empty sheetData': `<worksheet ${NS}><sheetData/></worksheet>`,
    'byte-order mark': `\uFEFF<?xml version="1.0" encoding="UTF-8"?><worksheet ${NS}><sheetData><row r="2"><c r="B2"><v>2</v></c></row></sheetData></worksheet>`,
  };
  for (const [name, xml] of Object.entries(cases)) {
    it(name, () => {
      const bytes = sheetXlsx(xml);
      const dom = readXlsxBytes(bytes, 'x', { dom: true });
      expect(dom.sheets[0]!.cells.size + (xml.includes('<sheetData/>') ? 1 : 0)).toBeGreaterThan(0);
      expect(plain(readXlsxBytes(bytes, 'x'))).toEqual(plain(dom));
    });
  }
  it('reports an invalid cell reference like the tree parser', () => {
    const bytes = sheetXlsx(`<worksheet ${NS}><sheetData><row r="1"><c r="A0"><v>2</v></c></row></sheetData></worksheet>`);
    expect(() => readXlsxBytes(bytes, 'x', { dom: true })).toThrow(/out of range/);
    expect(() => readXlsxBytes(bytes, 'x')).toThrow(/out of range/);
  });
});
