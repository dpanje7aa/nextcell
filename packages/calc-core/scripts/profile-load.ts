/**
 * Times each phase of opening a large, model-shaped SYNTHETIC workbook (monthly columns
 * rolling forward, cross-sheet links, subtotal rows). Cached values are computed here.
 * Run: pnpm --filter @app/calc-core exec tsx scripts/profile-load.ts <sheets> <rows> <cols> [outfile]
 *   or: ... profile-load.ts --file <existing.xlsx>
 */
import { readFileSync, writeFileSync, statSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { unzipSync, zipSync, strToU8 } from 'fflate';
import { ironCalcFactory } from '../src/engine/ironcalc.js';
import { WorkbookImpl } from '../src/workbook.js';
import { packageFeatures } from '../src/xlsx/package.js';
import { readXlsxBytes } from '../src/xlsx/reader.js';

function colName(c: number): string {
  let s = '';
  for (let n = c; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

function generate(sheets: number, rows: number, cols: number): Uint8Array {
  const files: Record<string, Uint8Array> = {};
  const names = Array.from({ length: sheets }, (_, i) => `Model${i + 1}`);
  let prev: Float64Array | null = null; // column C of the previous sheet
  for (let s = 0; s < sheets; s++) {
    const parts: string[] = ['<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'];
    const colC = new Float64Array(rows + 1);
    for (let r = 1; r <= rows; r++) {
      const row: string[] = [`<row r="${r}">`];
      const input = 100 + ((r * 7 + s * 13) % 97);
      row.push(`<c r="A${r}" t="inlineStr"><is><t>Line ${r}</t></is></c><c r="B${r}" s="1"><v>${input}</v></c>`);
      let v = prev ? prev[r]! + input : input * 1.5;
      row.push(`<c r="C${r}" s="1"><f>${prev ? `${names[s - 1]}!C${r}+B${r}` : `B${r}*1.5`}</f><v>${v}</v></c>`);
      colC[r] = v;
      for (let c = 4; c <= cols; c++) {
        v = v * 1.01 + 1;
        row.push(`<c r="${colName(c)}${r}" s="1"><f>${colName(c - 1)}${r}*1.01+1</f><v>${v}</v></c>`);
      }
      row.push('</row>');
      parts.push(row.join(''));
    }
    parts.push('</sheetData></worksheet>');
    files[`xl/worksheets/sheet${s + 1}.xml`] = strToU8(parts.join(''));
    prev = colC;
  }
  files['[Content_Types].xml'] = strToU8(
    `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${names.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`,
  );
  files['_rels/.rels'] = strToU8('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  files['xl/workbook.xml'] = strToU8(
    `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${names.map((n, i) => `<sheet name="${n}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>`,
  );
  files['xl/_rels/workbook.xml.rels'] = strToU8(
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${names.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId${sheets + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`,
  );
  files['xl/styles.xml'] = strToU8(
    '<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.00"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>',
  );
  return zipSync(files, { level: 1 });
}

const mb = (n: number) => Math.round(n / 1048576);
const timings: Record<string, number> = {};
function time<T>(label: string, fn: () => T): T {
  const t = performance.now();
  const out = fn();
  timings[label] = Math.round(performance.now() - t);
  (globalThis as { gc?: () => void }).gc?.();
  console.log(`${label.padEnd(34)} ${String(timings[label]).padStart(7)} ms   heap ${mb(process.memoryUsage().heapUsed)} MB  rss ${mb(process.memoryUsage().rss)} MB`);
  return out;
}

const args = process.argv.slice(2);
let file: string;
if (args[0] === '--file') {
  file = args[1]!;
} else {
  const [sheets, rows, cols] = args.slice(0, 3).map(Number) as [number, number, number];
  file = args[3] ?? join(tmpdir(), `profile-${sheets}x${rows}x${cols}.xlsx`);
  const bytes = generate(sheets, rows, cols);
  writeFileSync(file, bytes);
  console.log(`generated ${sheets} sheets x ${rows} rows x ${cols} cols = ${sheets * rows * cols} cells, ${sheets * rows * (cols - 2)} formulas`);
}
console.log(`file ${mb(statSync(file).size)} MB`);

const bytes = time('read file', () => new Uint8Array(readFileSync(file)));
const unz = time('unzip (1st, done inside reader)', () => unzipSync(bytes));
console.log(`  uncompressed ${mb(Object.values(unz).reduce((a, b) => a + b.length, 0))} MB`);
const raw = time('reader: XML -> raw cells', () => readXlsxBytes(bytes, file));
time('package features', () => packageFeatures(unz));
const engine = time('engine: IronCalc fromXlsx', () => ironCalcFactory.fromXlsx(file));
const wb = time('host: graph + first full recalc', () => new WorkbookImpl(file, raw, engine, ironCalcFactory));
const rep = time('parity report', () => wb.parityReport());
console.log(`  formulas ${rep.totalFormulaCells}, match ${rep.counts.match}, mismatch ${rep.counts.mismatch}`);
const first = time('getSheets', () => wb.getSheets())[0]!.name;
time('getCells A1:Z200', () => wb.getCells(first, 'A1:Z200'));
time('setCell (one input)', () => wb.setCell(first, 'B2', '555'));
time('setCell (second input)', () => wb.setCell(first, 'B3', '777'));
console.log('RESULT ' + JSON.stringify({ timings, formulas: rep.totalFormulaCells, match: rep.counts.match, rssMB: mb(process.memoryUsage().rss), maxRssMB: Math.round(process.resourceUsage().maxRSS / 1024) }));
