/**
 * Hand-built SpreadsheetML for SYNTHETIC test fixtures: we write the formulas and
 * the cached values ourselves, so every expected value is known exactly.
 */
import { strToU8, zipSync } from 'fflate';

export type SynthValue = number | string | boolean | { error: string };
export interface SynthCell {
  ref: string;
  /** cached value (or constant) */
  v?: SynthValue;
  /** formula without "=" */
  f?: string;
  /** shared formula: master has ref, children only si */
  shared?: { si: number; ref?: string };
  /** array formula master: the range it covers (legacy CSE array, or a dynamic-array spill with `dynamic`) */
  array?: string;
  /** mark an array master as a dynamic array (cm="1" with XLDAPR metadata, as Excel 365 writes it) */
  dynamic?: boolean;
  /** cellXfs index (see SynthWorkbook.numFmts: index i+1 uses numFmts[i]) */
  s?: number;
  /** write a string constant as an inline string (t="inlineStr") instead of the shared-string table */
  inline?: boolean;
}
export interface SynthSheet {
  name: string;
  cells: SynthCell[];
  /** part type; default worksheet. Chartsheets get no cell data. */
  kind?: 'worksheet' | 'macrosheet' | 'dialogsheet' | 'chartsheet';
  state?: 'hidden' | 'veryHidden';
}
export interface SynthWorkbook {
  sheets: SynthSheet[];
  names?: Array<{ name: string; refersTo: string; localSheetId?: number }>;
  date1904?: boolean;
  iterate?: boolean;
  externalLinks?: Array<{ target: string; sheet: string; cells: Record<string, number> }>;
  vbaProject?: Uint8Array;
  /** custom number formats; cellXfs index i+1 applies numFmts[i] */
  numFmts?: string[];
  /** docProps/app.xml Application / AppVersion (default: the SYNTHETIC marker, no version) */
  app?: string;
  appVersion?: string;
  /** omit docProps/app.xml entirely */
  noApp?: boolean;
  fullCalcOnLoad?: boolean;
  /** workbook.xml fileVersion appName (Excel writes "xl") */
  fileVersionApp?: string;
}

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function cellRC(ref: string): [number, number] {
  const m = /^([A-Z]+)(\d+)$/.exec(ref)!;
  let c = 0;
  for (const ch of m[1]!) c = c * 26 + ch.charCodeAt(0) - 64;
  return [Number(m[2]), c];
}

export function buildXlsx(wb: SynthWorkbook): Uint8Array {
  const sst: string[] = [];
  const sstIndex = (s: string) => {
    let i = sst.indexOf(s);
    if (i < 0) { sst.push(s); i = sst.length - 1; }
    return i;
  };
  const files: Record<string, Uint8Array> = {};
  const sheetXml = (sheet: SynthSheet) => {
    const rows = new Map<number, SynthCell[]>();
    for (const c of sheet.cells) {
      const [r] = cellRC(c.ref);
      if (!rows.has(r)) rows.set(r, []);
      rows.get(r)!.push(c);
    }
    const root = sheet.kind === 'macrosheet' ? 'xm:macrosheet' : sheet.kind === 'dialogsheet' ? 'dialogsheet' : 'worksheet';
    const rootNs = sheet.kind === 'macrosheet' ? `${NS} xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"` : NS;
    if (sheet.kind === 'chartsheet') return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<chartsheet ${NS}><sheetViews><sheetView workbookViewId="0"/></sheetViews></chartsheet>`;
    let xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<${root} ${rootNs}><sheetData>`;
    for (const r of [...rows.keys()].sort((a, b) => a - b)) {
      xml += `<row r="${r}">`;
      for (const c of rows.get(r)!.sort((a, b) => cellRC(a.ref)[1] - cellRC(b.ref)[1])) {
        let t = '';
        let v = '';
        if (c.v !== undefined) {
          if (typeof c.v === 'number') v = String(c.v);
          else if (typeof c.v === 'boolean') { t = 'b'; v = c.v ? '1' : '0'; }
          else if (typeof c.v === 'string') {
            if (c.f !== undefined || c.shared) { t = 'str'; v = esc(c.v); } else { t = 's'; v = String(sstIndex(c.v)); }
          } else { t = 'e'; v = esc(c.v.error); }
        }
        if (c.inline && typeof c.v === 'string' && c.f === undefined) { t = 'inlineStr'; }
        let f = '';
        if (c.array) f = `<f t="array" ref="${c.array}">${esc(c.f ?? '')}</f>`;
        else if (c.shared) f = c.shared.ref ? `<f t="shared" ref="${c.shared.ref}" si="${c.shared.si}">${esc(c.f ?? '')}</f>` : `<f t="shared" si="${c.shared.si}"/>`;
        else if (c.f !== undefined) f = `<f>${esc(c.f)}</f>`;
        const val = c.v === undefined ? '' : t === 'inlineStr' ? `<is><t xml:space="preserve">${esc(String(c.v))}</t></is>` : `<v>${v}</v>`;
        xml += `<c r="${c.ref}"${c.s !== undefined ? ` s="${c.s}"` : ''}${t ? ` t="${t}"` : ''}${c.dynamic ? ' cm="1"' : ''}>${f}${val}</c>`;
      }
      xml += '</row>';
    }
    return xml + `</sheetData></${root}>`;
  };

  const wbRels: string[] = [];
  const partOf = (s: SynthSheet, i: number) => {
    switch (s.kind) {
      case 'macrosheet': return { path: `xl/macrosheets/sheet${i + 1}.xml`, rel: 'http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet', ct: 'application/vnd.ms-excel.macrosheet+xml' };
      case 'dialogsheet': return { path: `xl/dialogsheets/sheet${i + 1}.xml`, rel: `${REL}/dialogsheet`, ct: 'application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml' };
      case 'chartsheet': return { path: `xl/chartsheets/sheet${i + 1}.xml`, rel: `${REL}/chartsheet`, ct: 'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml' };
      default: return { path: `xl/worksheets/sheet${i + 1}.xml`, rel: `${REL}/worksheet`, ct: 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml' };
    }
  };
  wb.sheets.forEach((s, i) => {
    const part = partOf(s, i);
    files[part.path] = strToU8(sheetXml(s));
    wbRels.push(`<Relationship Id="rId${i + 1}" Type="${part.rel}" Target="${part.path.slice(3)}"/>`);
  });
  const hasDynamic = wb.sheets.some((s) => s.cells.some((c) => c.dynamic));
  let next = wb.sheets.length + 1;
  const stylesId = next++;
  wbRels.push(`<Relationship Id="rId${stylesId}" Type="${REL}/styles" Target="styles.xml"/>`);
  const sstId = next++;
  wbRels.push(`<Relationship Id="rId${sstId}" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/>`);
  const extRefs: string[] = [];
  (wb.externalLinks ?? []).forEach((e, i) => {
    const id = next++;
    wbRels.push(`<Relationship Id="rId${id}" Type="${REL}/externalLink" Target="externalLinks/externalLink${i + 1}.xml"/>`);
    extRefs.push(`<externalReference r:id="rId${id}"/>`);
    const cells = Object.entries(e.cells).map(([ref, val]) => `<row r="${cellRC(ref)[0]}"><cell r="${ref}"><v>${val}</v></cell></row>`).join('');
    files[`xl/externalLinks/externalLink${i + 1}.xml`] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<externalLink ${NS}><externalBook r:id="rId1"><sheetNames><sheetName val="${esc(e.sheet)}"/></sheetNames><sheetDataSet><sheetData sheetId="0">${cells}</sheetData></sheetDataSet></externalBook></externalLink>`);
    files[`xl/externalLinks/_rels/externalLink${i + 1}.xml.rels`] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/externalLinkPath" Target="${esc(e.target)}" TargetMode="External"/></Relationships>`);
  });
  if (wb.vbaProject) {
    const id = next++;
    wbRels.push(`<Relationship Id="rId${id}" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>`);
    files['xl/vbaProject.bin'] = wb.vbaProject;
  }

  if (hasDynamic) {
    const id = next++;
    wbRels.push(`<Relationship Id="rId${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>`);
    files['xl/metadata.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`);
  }
  const sheetsXml = wb.sheets.map((s, i) => `<sheet name="${esc(s.name)}" sheetId="${i + 1}"${s.state ? ` state="${s.state}"` : ''} r:id="rId${i + 1}"/>`).join('');
  const namesXml = wb.names?.length
    ? `<definedNames>${wb.names.map((n) => `<definedName name="${esc(n.name)}"${n.localSheetId !== undefined ? ` localSheetId="${n.localSheetId}"` : ''}>${esc(n.refersTo)}</definedName>`).join('')}</definedNames>`
    : '';
  files['xl/workbook.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook ${NS}>${wb.fileVersionApp ? `<fileVersion appName="${esc(wb.fileVersionApp)}" lastEdited="7" lowestEdited="7" rupBuild="27425"/>` : ''}<workbookPr${wb.date1904 ? ' date1904="1"' : ''}/><sheets>${sheetsXml}</sheets>${extRefs.length ? `<externalReferences>${extRefs.join('')}</externalReferences>` : ''}${namesXml}<calcPr calcId="191029"${wb.iterate ? ' iterate="1"' : ''}${wb.fullCalcOnLoad ? ' fullCalcOnLoad="1"' : ''}/></workbook>`);
  files['xl/_rels/workbook.xml.rels'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${wbRels.join('')}</Relationships>`);
  files['xl/sharedStrings.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst ${NS} count="${sst.length}" uniqueCount="${sst.length}">${sst.map((s) => `<si><t xml:space="preserve">${esc(s)}</t></si>`).join('')}</sst>`);
  const fmts = wb.numFmts ?? [];
  files['xl/styles.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet ${NS}><numFmts count="${fmts.length}">${fmts.map((f, i) => `<numFmt numFmtId="${164 + i}" formatCode="${esc(f)}"/>`).join('')}</numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${fmts.length + 1}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>${fmts.map((_, i) => `<xf numFmtId="${164 + i}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`).join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`);
  files['_rels/.rels'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/>${wb.noApp ? '' : `<Relationship Id="rId2" Type="${REL}/extended-properties" Target="docProps/app.xml"/>`}</Relationships>`);
  if (!wb.noApp) files['docProps/app.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>${esc(wb.app ?? 'calc-core SYNTHETIC fixture (hand-written cached values)')}</Application>${wb.appVersion ? `<AppVersion>${esc(wb.appVersion)}</AppVersion>` : ''}</Properties>`);
  const wbType = wb.vbaProject ? 'application/vnd.ms-excel.sheet.macroEnabled.main+xml' : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
  files['[Content_Types].xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${wb.vbaProject ? '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>' : ''}<Override PartName="/xl/workbook.xml" ContentType="${wbType}"/>${wb.sheets.map((s, i) => `<Override PartName="/${partOf(s, i).path}" ContentType="${partOf(s, i).ct}"/>`).join('')}${hasDynamic ? '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>' : ''}<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>${(wb.externalLinks ?? []).map((_, i) => `<Override PartName="/xl/externalLinks/externalLink${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>`).join('')}${wb.noApp ? '' : '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'}</Types>`);
  return zipSync(files, { level: 6, mtime: new Date('2026-01-01T00:00:00Z') });
}
