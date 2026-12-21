/**
 * Corrections applied to the engine's xlsx output before it is written to its final path. The
 * engine (IronCalc 0.9) writes the cells, styles, names, column widths, row heights, frozen panes
 * and the file's own merges, but:
 * - it has no API to add or remove merges: merges changed in NextCell are written here;
 * - it writes `<calcPr/>`, dropping iterative calculation (a model with intended circular
 *   references then shows #CIRC! when reopened): the file's iterate settings are written back;
 * - it writes no `<sheetFormatPr>` (default column width / row height): the file's are written back;
 * - it marks every font `scheme="minor"`, which tells Excel to show the theme font instead of the
 *   font's own name: the marker is kept only on fonts that are the theme's font;
 * - its values for cells NextCell computes itself (registered UDFs, iterative calculation) are
 *   the engine's, not NextCell's: those cached values are replaced;
 * - it stores directory entries in the zip: dropped.
 */
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import type { CellValue } from '../contract.js';
import { sheetParts } from './package.js';

export interface SheetFormatDefaults {
  baseColWidth?: number;
  defaultColWidth?: number;
  defaultRowHeight?: number;
}

export interface SavePatch {
  /** By sheet order in the saved workbook. */
  sheets: Array<{ merges?: string[]; format?: SheetFormatDefaults; values?: Map<string, CellValue> }>;
  calc?: { iterate: boolean; iterateCount?: number; iterateDelta?: number };
}

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

export function patchSavedPackage(bytes: Uint8Array, patch: SavePatch): Uint8Array {
  const files = unzipSync(bytes);
  const out: Record<string, Uint8Array> = {};
  for (const [k, v] of Object.entries(files)) if (!k.endsWith('/')) out[k] = v;
  const parts = sheetParts(out);
  patch.sheets.forEach((p, i) => {
    const part = parts[i]?.part;
    if (!part || !out[part]) return;
    let x = strFromU8(out[part]!);
    if (p.merges) x = setMerges(x, p.merges);
    if (p.format) x = setSheetFormat(x, p.format);
    if (p.values?.size) x = setCachedValues(x, p.values);
    out[part] = strToU8(x);
  });
  if (patch.calc?.iterate && out['xl/workbook.xml']) {
    const c = patch.calc;
    const attrs = ` iterate="1"${c.iterateCount !== undefined ? ` iterateCount="${c.iterateCount}"` : ''}${c.iterateDelta !== undefined ? ` iterateDelta="${c.iterateDelta}"` : ''}`;
    let wb = strFromU8(out['xl/workbook.xml']!);
    if (/<calcPr\b[^>]*\/>/.test(wb)) wb = wb.replace(/<calcPr\b([^>]*)\/>/, (_m, a: string) => `<calcPr${a.replace(/\s(iterate|iterateCount|iterateDelta)="[^"]*"/g, '')}${attrs}/>`);
    else if (/<calcPr\b[^>]*>/.test(wb)) wb = wb.replace(/<calcPr\b([^>]*)>/, (_m, a: string) => `<calcPr${a.replace(/\s(iterate|iterateCount|iterateDelta)="[^"]*"/g, '')}${attrs}>`);
    else wb = wb.replace('</workbook>', `<calcPr${attrs}/></workbook>`);
    out['xl/workbook.xml'] = strToU8(wb);
  }
  if (out['xl/styles.xml']) out['xl/styles.xml'] = strToU8(fixFontSchemes(strFromU8(out['xl/styles.xml']!), strFromU8(out['xl/theme/theme1.xml'] ?? new Uint8Array())));
  return zipSync(out, { level: 6 });
}

function setMerges(x: string, merges: string[]): string {
  const el = merges.length ? `<mergeCells count="${merges.length}">${merges.map((m) => `<mergeCell ref="${esc(m)}"/>`).join('')}</mergeCells>` : '';
  if (/<mergeCells\b[\s\S]*?<\/mergeCells>/.test(x)) return x.replace(/<mergeCells\b[\s\S]*?<\/mergeCells>/, el);
  if (/<mergeCells\b[^>]*\/>/.test(x)) return x.replace(/<mergeCells\b[^>]*\/>/, el);
  if (!el) return x;
  // Schema order: sheetData, sheetCalcPr, sheetProtection, protectedRanges, scenarios, autoFilter, sortState, dataConsolidate, customSheetViews, mergeCells.
  const after = /<\/(customSheetViews|dataConsolidate|sortState|autoFilter|scenarios|protectedRanges)>|<(sheetProtection|sheetCalcPr|autoFilter|sortState|dataConsolidate)\b[^>]*\/>/g;
  let pos = -1;
  for (const m of x.matchAll(after)) pos = m.index! + m[0].length;
  if (pos < 0) {
    const sd = x.indexOf('</sheetData>');
    if (sd >= 0) pos = sd + '</sheetData>'.length;
    else {
      const self = /<sheetData\s*\/>/.exec(x);
      if (!self) return x;
      pos = self.index + self[0].length;
    }
  }
  return x.slice(0, pos) + el + x.slice(pos);
}

function setSheetFormat(x: string, f: SheetFormatDefaults): string {
  const attrs: string[] = [];
  if (f.baseColWidth !== undefined) attrs.push(`baseColWidth="${f.baseColWidth}"`);
  if (f.defaultColWidth !== undefined) attrs.push(`defaultColWidth="${f.defaultColWidth}"`);
  attrs.push(`defaultRowHeight="${f.defaultRowHeight ?? 15}"`);
  const el = `<sheetFormatPr ${attrs.join(' ')}/>`;
  if (/<sheetFormatPr\b[^>]*\/>/.test(x)) return x.replace(/<sheetFormatPr\b[^>]*\/>/, el);
  if (/<sheetFormatPr\b[\s\S]*?<\/sheetFormatPr>/.test(x)) return x.replace(/<sheetFormatPr\b[\s\S]*?<\/sheetFormatPr>/, el);
  // Schema order: sheetPr, dimension, sheetViews, sheetFormatPr, cols, sheetData.
  const sv = x.indexOf('</sheetViews>');
  if (sv >= 0) return x.slice(0, sv + 13) + el + x.slice(sv + 13);
  const anchor = /<(cols|sheetData)\b/.exec(x);
  return anchor ? x.slice(0, anchor.index) + el + x.slice(anchor.index) : x;
}

function setCachedValues(x: string, values: Map<string, CellValue>): string {
  return x.replace(/<c\b([^>]*?)(\/>|>([\s\S]*?)<\/c>)/g, (whole, attrs: string, _end: string, inner: string | undefined) => {
    const ref = /\br="([A-Z]+\d+)"/.exec(attrs)?.[1];
    if (!ref || !values.has(ref) || !inner || !/<f\b/.test(inner)) return whole;
    const v = values.get(ref)!;
    const f = /<f\b[^>]*\/>|<f\b[^>]*>[\s\S]*?<\/f>/.exec(inner)?.[0] ?? '';
    const base = attrs.replace(/\st="[^"]*"/, '');
    if (v === null) return `<c${base}>${f}</c>`;
    if (typeof v === 'number') return `<c${base}>${f}<v>${v}</v></c>`;
    if (typeof v === 'boolean') return `<c${base} t="b">${f}<v>${v ? 1 : 0}</v></c>`;
    if (/^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!)$/.test(v)) return `<c${base} t="e">${f}<v>${esc(v)}</v></c>`;
    return `<c${base} t="str">${f}<v>${esc(v)}</v></c>`;
  });
}

/** Keep scheme="minor"/"major" only on fonts that are the theme's minor/major font. */
function fixFontSchemes(styles: string, theme: string): string {
  const minor = /<a:minorFont>\s*<a:latin\b[^>]*typeface="([^"]*)"/.exec(theme)?.[1];
  const major = /<a:majorFont>\s*<a:latin\b[^>]*typeface="([^"]*)"/.exec(theme)?.[1];
  return styles.replace(/<font>([\s\S]*?)<\/font>|<font\b[^>]*>([\s\S]*?)<\/font>/g, (whole) => {
    const scheme = /<scheme val="(minor|major)"\/>/.exec(whole)?.[1];
    if (!scheme) return whole;
    const name = /<name val="([^"]*)"\/>/.exec(whole)?.[1];
    const themeFont = scheme === 'minor' ? minor : major;
    if (name && themeFont && name.toLowerCase() === themeFont.toLowerCase()) return whole;
    return whole.replace(/<scheme val="(minor|major)"\/>/, '');
  });
}
