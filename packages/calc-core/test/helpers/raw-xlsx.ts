/**
 * SYNTHETIC workbooks from hand-written XML parts, for formatting tests: the test writes
 * styles.xml, theme1.xml and each worksheet's XML itself, so expected colours and sizes
 * are read off the XML in the test, never from the reader under test.
 */
import { strToU8, zipSync } from 'fflate';

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export interface RawSheetPart {
  name: string;
  /** Children of <worksheet>, e.g. `<sheetViews>…</sheetViews><cols>…</cols><sheetData>…</sheetData><mergeCells>…`. */
  body: string;
  /** Table parts (full <table> XML) attached to the sheet. */
  tables?: string[];
}

export interface RawBook {
  sheets: RawSheetPart[];
  /** Full styles.xml. */
  styles: string;
  /** Full theme1.xml (omit for none). */
  theme?: string;
}

export function worksheet(body: string): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet ${NS} xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">${body}</worksheet>`;
}

/**
 * styles.xml around the given children. A <cellStyles> element is added after <cellXfs> when
 * absent: IronCalc aborts on a styles part without one.
 */
export const stylesXml = (inner: string) => {
  const body = inner.includes('<cellStyles') ? inner : inner.replace('</cellXfs>', '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet ${NS}>${body}</styleSheet>`;
};

/** A theme part with the given colour scheme (12 "RRGGBB" values in file order dk1, lt1, dk2, lt2, accent1..6, hlink, folHlink). */
export function themeXml(colors: string[], dk1Sys = true): string {
  const names = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
  const el = (n: string, i: number) =>
    i === 0 && dk1Sys ? `<a:dk1><a:sysClr val="windowText" lastClr="${colors[0]}"/></a:dk1>` : i === 1 && dk1Sys ? `<a:lt1><a:sysClr val="window" lastClr="${colors[1]}"/></a:lt1>` : `<a:${n}><a:srgbClr val="${colors[i]}"/></a:${n}>`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements><a:clrScheme name="Office">${names.map(el).join('')}</a:clrScheme></a:themeElements></a:theme>`;
}

export function buildRawXlsx(book: RawBook): Uint8Array {
  const files: Record<string, Uint8Array> = {};
  const rels: string[] = [];
  const overrides: string[] = [];
  let tableN = 0;
  book.sheets.forEach((s, i) => {
    const path = `xl/worksheets/sheet${i + 1}.xml`;
    let body = s.body;
    const sheetRels: string[] = [];
    if (s.tables?.length) {
      const parts = s.tables.map((t, k) => {
        const n = ++tableN;
        files[`xl/tables/table${n}.xml`] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${t}`);
        overrides.push(`<Override PartName="/xl/tables/table${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`);
        sheetRels.push(`<Relationship Id="rIdT${k + 1}" Type="${REL}/table" Target="../tables/table${n}.xml"/>`);
        return `<tablePart r:id="rIdT${k + 1}"/>`;
      });
      body += `<tableParts count="${parts.length}">${parts.join('')}</tableParts>`;
      files[`xl/worksheets/_rels/sheet${i + 1}.xml.rels`] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheetRels.join('')}</Relationships>`);
    }
    files[path] = strToU8(worksheet(body));
    rels.push(`<Relationship Id="rId${i + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`);
    overrides.push(`<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`);
  });
  const n = book.sheets.length;
  rels.push(`<Relationship Id="rId${n + 1}" Type="${REL}/styles" Target="styles.xml"/>`);
  files['xl/styles.xml'] = strToU8(book.styles);
  overrides.push('<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>');
  if (book.theme) {
    rels.push(`<Relationship Id="rId${n + 2}" Type="${REL}/theme" Target="theme/theme1.xml"/>`);
    files['xl/theme/theme1.xml'] = strToU8(book.theme);
    overrides.push('<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>');
  }
  const sheets = book.sheets.map((s, i) => `<sheet name="${s.name}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('');
  files['xl/workbook.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook ${NS}><workbookPr/><sheets>${sheets}</sheets><calcPr calcId="191029"/></workbook>`);
  files['xl/_rels/workbook.xml.rels'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`);
  files['_rels/.rels'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="${REL}/extended-properties" Target="docProps/app.xml"/></Relationships>`);
  files['docProps/app.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>calc-core SYNTHETIC formatting fixture</Application></Properties>`);
  files['[Content_Types].xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${overrides.join('')}<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>`);
  return zipSync(files, { level: 6, mtime: new Date('2026-01-01T00:00:00Z') });
}

/** <c> elements: numbers as <v>, strings inline, formulas with <f>. */
export function cell(ref: string, v: number | string | null, opts: { s?: number; f?: string } = {}): string {
  const s = opts.s !== undefined ? ` s="${opts.s}"` : '';
  const f = opts.f ? `<f>${opts.f.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')}</f>` : '';
  if (v === null) return `<c r="${ref}"${s}>${f}</c>`;
  if (typeof v === 'number') return `<c r="${ref}"${s}>${f}<v>${v}</v></c>`;
  if (opts.f) return `<c r="${ref}"${s} t="str">${f}<v>${v}</v></c>`;
  return `<c r="${ref}"${s} t="inlineStr"><is><t>${v.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</t></is></c>`;
}

export function rows(cells: string[]): string {
  const byRow = new Map<number, string[]>();
  for (const c of cells) {
    const r = Number(/r="[A-Z]+(\d+)"/.exec(c)![1]);
    if (!byRow.has(r)) byRow.set(r, []);
    byRow.get(r)!.push(c);
  }
  return [...byRow.entries()].sort((a, b) => a[0] - b[0]).map(([r, cs]) => `<row r="${r}">${cs.join('')}</row>`).join('');
}
