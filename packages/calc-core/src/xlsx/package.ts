/**
 * Package-level facts about an xlsx/xlsm zip, independent of the engine: what features it holds
 * (to tell the user exactly what a save would drop) and structural checks of a written file.
 */
import { Buffer } from 'node:buffer';
import { strFromU8 } from 'fflate';

export interface FeatureCount {
  count: number;
  /** Sheet names (or part names) where it occurs. */
  where: string[];
}

export interface FeatureDef {
  kind: string;
  /** Plain-language name, plural. */
  label: string;
  /** Singular form. */
  one: string;
}

export const FEATURES: FeatureDef[] = [
  { kind: 'charts', label: 'charts', one: 'chart' },
  { kind: 'images', label: 'pictures', one: 'picture' },
  { kind: 'shapes', label: 'shapes or text boxes', one: 'shape or text box' },
  { kind: 'pivot-tables', label: 'pivot tables', one: 'pivot table' },
  { kind: 'vba', label: 'VBA macro project', one: 'VBA macro project' },
  { kind: 'comments', label: 'cell comments or notes', one: 'cell comment or note' },
  { kind: 'conditional-formats', label: 'conditional formatting rules', one: 'conditional formatting rule' },
  { kind: 'data-validation', label: 'data validation rules (drop-down lists, input limits)', one: 'data validation rule (drop-down list or input limit)' },
  { kind: 'tables', label: 'Excel tables (and their table styles)', one: 'Excel table (and its table style)' },
  { kind: 'hyperlinks', label: 'hyperlinks', one: 'hyperlink' },
  { kind: 'external-links', label: 'links to other workbooks', one: 'link to another workbook' },
  { kind: 'print-settings', label: "sheets' print settings (page setup, headers and footers, print areas)", one: "sheet's print settings (page setup, headers and footers, print areas)" },
  { kind: 'protection', label: 'sheet or workbook protection settings', one: 'sheet or workbook protection setting' },
  { kind: 'autofilter', label: 'filters (AutoFilter)', one: 'filter (AutoFilter)' },
  { kind: 'sparklines', label: 'sparkline groups', one: 'sparkline group' },
  { kind: 'slicers', label: 'slicers or timelines', one: 'slicer or timeline' },
  { kind: 'form-controls', label: 'form controls or ActiveX controls', one: 'form control or ActiveX control' },
  { kind: 'data-connections', label: 'data connections or queries', one: 'data connection or query' },
  { kind: 'outline', label: 'row or column groupings (outline)', one: 'row or column grouping (outline)' },
  { kind: 'rich-text', label: 'texts with mixed formatting inside one cell (rich text; saved as plain text)', one: 'text with mixed formatting inside one cell (rich text; saved as plain text)' },
  { kind: 'custom-xml', label: 'custom XML parts', one: 'custom XML part' },
];

const dec = (b: Uint8Array | undefined) => (b ? strFromU8(b) : '');
const countOf = (s: string, re: RegExp) => s.match(re)?.length ?? 0;

/** Sheet part path → sheet name, from workbook.xml and its relationships. */
export function sheetParts(files: Record<string, Uint8Array>): Array<{ name: string; part: string }> {
  const wb = dec(files['xl/workbook.xml']);
  const rels = dec(files['xl/_rels/workbook.xml.rels']);
  const target = new Map<string, string>();
  for (const m of rels.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
    const id = /\bId="([^"]*)"/.exec(m[1]!)?.[1];
    const t = /\bTarget="([^"]*)"/.exec(m[1]!)?.[1];
    if (id && t) target.set(id, t.startsWith('/') ? t.slice(1) : `xl/${t}`);
  }
  const out: Array<{ name: string; part: string }> = [];
  for (const m of wb.matchAll(/<sheet\b([^>]*)\/?>/g)) {
    const name = /\bname="([^"]*)"/.exec(m[1]!)?.[1] ?? '';
    const rid = /\br:id="([^"]*)"/.exec(m[1]!)?.[1] ?? '';
    const part = target.get(rid);
    if (part) out.push({ name: decodeXmlAttr(name), part: normalisePath(part) });
  }
  return out;
}

function normalisePath(p: string): string {
  const out: string[] = [];
  for (const seg of p.split('/')) {
    if (seg === '..') out.pop();
    else if (seg && seg !== '.') out.push(seg);
  }
  return out.join('/');
}

export function decodeXmlAttr(s: string): string {
  return s.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
}

/** Count every feature of FEATURES in the package. */
export function packageFeatures(files: Record<string, Uint8Array>): Map<string, FeatureCount> {
  const out = new Map<string, FeatureCount>();
  const add = (kind: string, n: number, where: string) => {
    if (!n) return;
    const f = out.get(kind) ?? { count: 0, where: [] };
    f.count += n;
    if (where && !f.where.includes(where)) f.where.push(where);
    out.set(kind, f);
  };
  const names = Object.keys(files);
  const sheets = sheetParts(files);
  const sheetOfPart = new Map(sheets.map((s) => [s.part, s.name]));
  // Drawings → sheet, through the sheet relationships.
  const drawingSheet = new Map<string, string>();
  for (const s of sheets) {
    const dir = s.part.slice(0, s.part.lastIndexOf('/'));
    const rels = dec(files[`${dir}/_rels/${s.part.slice(s.part.lastIndexOf('/') + 1)}.rels`]);
    for (const m of rels.matchAll(/Target="([^"]*)"/g)) drawingSheet.set(normalisePath(`${dir}/${m[1]}`), s.name);
  }
  for (const n of names) {
    if (/^xl\/charts\/chart\d+\.xml$/.test(n)) add('charts', 1, '');
    else if (/^xl\/media\//.test(n) && !n.endsWith('/')) add('images', 1, '');
    else if (/^xl\/pivotTables\/pivotTable\d+\.xml$/.test(n)) add('pivot-tables', 1, '');
    else if (/^xl\/vbaProject\.bin$/i.test(n)) add('vba', 1, '');
    else if (/^xl\/tables\/table\d+\.xml$/.test(n)) add('tables', 1, '');
    else if (/^xl\/externalLinks\/externalLink\d+\.xml$/.test(n)) add('external-links', 1, '');
    else if (/^xl\/(slicers|timelines)\/.+\.xml$/.test(n)) add('slicers', 1, '');
    else if (/^xl\/(ctrlProps|activeX)\/.+\.(xml|bin)$/.test(n)) add('form-controls', 1, '');
    else if (/^xl\/(connections\.xml|queryTables\/)/.test(n) && !n.endsWith('/')) add('data-connections', 1, '');
    else if (/^customXml\/item\d+\.xml$/.test(n)) add('custom-xml', 1, '');
    else if (/^xl\/comments\d*\.xml$/.test(n)) add('comments', countOf(dec(files[n]), /<comment\b/g), '');
    else if (/^xl\/drawings\/drawing\d+\.xml$/.test(n)) {
      const x = dec(files[n]);
      add('shapes', countOf(x, /<xdr:sp\b/g), drawingSheet.get(n) ?? '');
    }
  }
  for (const s of sheets) {
    const part = files[s.part];
    if (!part?.length) continue;
    // The cells themselves hold none of these elements: only the parts around <sheetData>
    // are decoded and searched (a large sheet is never turned into one string).
    const buf = Buffer.from(part.buffer, part.byteOffset, part.byteLength);
    const open = buf.indexOf('<sheetData');
    const close = open < 0 ? -1 : buf.lastIndexOf('</sheetData>');
    let x: string;
    let outlineInCells = 0;
    if (close > open) {
      x = buf.toString('utf8', 0, open) + buf.toString('utf8', close);
      for (let i = buf.indexOf('outlineLevel="', open); i >= 0 && i < close; i = buf.indexOf('outlineLevel="', i + 14)) {
        const d = buf[i + 14]!;
        if (d >= 0x31 && d <= 0x39) outlineInCells++;
      }
    } else x = dec(part);
    add('outline', outlineInCells, s.name);
    add('conditional-formats', countOf(x, /<(x14:)?conditionalFormatting\b/g), s.name);
    add('data-validation', countOf(x, /<(x14:)?dataValidation\b/g), s.name);
    add('hyperlinks', countOf(x, /<hyperlink\b/g), s.name);
    add('print-settings', countOf(x, /<(pageSetup|headerFooter|printOptions|rowBreaks|colBreaks)\b/g) ? 1 : 0, s.name);
    add('protection', countOf(x, /<(sheetProtection|protectedRange)\b/g), s.name);
    add('autofilter', countOf(x, /<autoFilter\b/g), s.name);
    add('sparklines', countOf(x, /<x14:sparklineGroup\b/g), s.name);
    add('outline', countOf(x, /\boutlineLevel="[1-9]/g), s.name);
    if (countOf(x, /<(drawing|legacyDrawing)\b/g)) {
      // charts/pictures are counted from their parts; record which sheets carry drawings
      for (const kind of ['charts', 'images']) {
        const f = out.get(kind);
        if (f && !f.where.includes(s.name)) f.where.push(s.name);
      }
    }
  }
  const wb = dec(files['xl/workbook.xml']);
  add('protection', countOf(wb, /<workbookProtection\b/g), 'workbook');
  add('print-settings', countOf(wb, /<definedName\b[^>]*name="_xlnm\.(Print_Area|Print_Titles)"/g) ? 1 : 0, 'workbook');
  add('rich-text', countOf(dec(files['xl/sharedStrings.xml']), /<si>\s*<r>/g), '');
  // Keep sheetOfPart referenced for callers wanting part names.
  void sheetOfPart;
  return out;
}

// ---------------------------------------------------------------- structural validation
/** Strict well-formedness check (tags balance, attributes quoted); returns a problem or null. */
export function xmlProblem(xml: string): string | null {
  const stack: string[] = [];
  let i = 0;
  if (xml.charCodeAt(0) === 0xfeff) i = 1;
  const n = xml.length;
  while (i < n) {
    const lt = xml.indexOf('<', i);
    if (lt < 0) break;
    const text = xml.slice(i, lt);
    if (/&(?!(amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);)/.test(text)) return `unescaped & near offset ${i}`;
    if (xml.startsWith('<?', lt)) {
      const e = xml.indexOf('?>', lt);
      if (e < 0) return 'unterminated processing instruction';
      i = e + 2;
      continue;
    }
    if (xml.startsWith('<!--', lt)) {
      const e = xml.indexOf('-->', lt);
      if (e < 0) return 'unterminated comment';
      i = e + 3;
      continue;
    }
    if (xml.startsWith('<![CDATA[', lt)) {
      const e = xml.indexOf(']]>', lt);
      if (e < 0) return 'unterminated CDATA';
      i = e + 3;
      continue;
    }
    const gt = xml.indexOf('>', lt);
    if (gt < 0) return 'unterminated tag';
    const tag = xml.slice(lt + 1, gt);
    if (tag.startsWith('/')) {
      const name = tag.slice(1).trim();
      const open = stack.pop();
      if (open !== name) return `closing </${name}> does not match <${open ?? '(none)'}>`;
    } else {
      const selfClose = tag.endsWith('/');
      const body = selfClose ? tag.slice(0, -1) : tag;
      const m = /^([A-Za-z_][\w.:-]*)([\s\S]*)$/.exec(body);
      if (!m) return `bad tag <${tag.slice(0, 30)}>`;
      const attrs = m[2]!.trim();
      if (attrs && !/^([A-Za-z_][\w.:-]*\s*=\s*("[^"<]*"|'[^'<]*')\s*)*$/.test(attrs)) return `bad attributes in <${m[1]}>`;
      if (!selfClose) stack.push(m[1]!);
    }
    i = gt + 1;
  }
  if (stack.length) return `unclosed <${stack[stack.length - 1]}>`;
  return null;
}

/** Problems with a written package: malformed XML, missing content types or relationship targets. */
export function packageProblems(files: Record<string, Uint8Array>): string[] {
  const problems: string[] = [];
  const names = Object.keys(files).filter((n) => !n.endsWith('/'));
  for (const req of ['[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/styles.xml']) if (!files[req]) problems.push(`missing part ${req}`);
  for (const n of names) {
    if (!/\.(xml|rels|vml)$/i.test(n)) continue;
    const p = xmlProblem(dec(files[n]));
    if (p) problems.push(`${n}: ${p}`);
  }
  const ct = dec(files['[Content_Types].xml']);
  const defaults = new Set([...ct.matchAll(/<Default\b[^>]*Extension="([^"]+)"/g)].map((m) => m[1]!.toLowerCase()));
  const overrides = new Set([...ct.matchAll(/<Override\b[^>]*PartName="([^"]+)"/g)].map((m) => m[1]!.replace(/^\//, '')));
  for (const n of names) {
    if (n === '[Content_Types].xml') continue;
    const ext = n.slice(n.lastIndexOf('.') + 1).toLowerCase();
    if (!overrides.has(n) && !defaults.has(ext)) problems.push(`${n}: no content type`);
  }
  for (const o of overrides) if (!files[o]) problems.push(`content type override for missing part ${o}`);
  for (const n of names) {
    const m = /^(.*?)_rels\/([^/]+)\.rels$/.exec(n);
    if (!m) continue;
    const dir = m[1]!.replace(/\/$/, '');
    for (const r of dec(files[n]).matchAll(/<Relationship\b([^>]*)\/?>/g)) {
      if (/TargetMode="External"/.test(r[1]!)) continue;
      const t = /\bTarget="([^"]*)"/.exec(r[1]!)?.[1];
      if (!t) continue;
      const path = t.startsWith('/') ? t.slice(1) : normalisePath(`${dir ? dir + '/' : ''}${t}`);
      if (!files[path]) problems.push(`${n}: relationship target ${path} is missing`);
    }
  }
  if (!sheetParts(files).length) problems.push('workbook has no resolvable sheets');
  return problems;
}
