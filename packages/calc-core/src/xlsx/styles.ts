/**
 * Independent reader for cell formatting (styles.xml + theme1.xml + worksheet layout
 * elements). Every colour is resolved to a concrete "#RRGGBB": theme colours with
 * tint (Excel's HLS lightness rule), the indexed palette (the file's own
 * <indexedColors> when present) and plain ARGB values (alpha ignored, as Excel does).
 */
import type { BorderLineStyle, BorderSide, CellStyle, FontStyle, SheetLayout } from '../contract.js';
import { formatCell, parseArea } from '../refs.js';
import type { RawLayout, RawTable } from './reader.js';
import { child, children, parseXml, type XmlElement } from './xml.js';

/** Excel's default 64-colour palette (indexed colours 0..63). 64 = system foreground, 65 = system background. */
export const DEFAULT_INDEXED: readonly string[] = [
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
  '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
  '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
  '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333',
].map((h) => '#' + h);

/** Office 2013-2022 default theme, used when the file has no theme part (Excel index order). */
const DEFAULT_THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'].map((h) => '#' + h);

export interface ColorContext {
  /** Theme colours in the order styles.xml indexes them: lt1, dk1, lt2, dk2, accent1..6, hlink, folHlink. */
  theme: string[];
  indexed: string[];
}

/**
 * theme1.xml lists dk1, lt1, dk2, lt2, accent1..6, hlink, folHlink; styles.xml `theme="n"`
 * indexes them with the first two pairs swapped (0 = lt1 "Background 1", 1 = dk1 "Text 1").
 */
export function parseTheme(xml: string | undefined): string[] {
  if (!xml) return [...DEFAULT_THEME];
  const scheme = findFirst(parseXml(xml), 'clrScheme');
  if (!scheme) return [...DEFAULT_THEME];
  const order = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
  const fileOrder = order.map((name, i) => {
    const el = child(scheme, name);
    const c = el?.children[0];
    const hex = c?.name === 'srgbClr' ? c.attrs.val : c?.name === 'sysClr' ? c.attrs.lastClr ?? (c.attrs.val === 'window' ? 'FFFFFF' : '000000') : undefined;
    return hex && /^[0-9A-Fa-f]{6}$/.test(hex) ? '#' + hex.toUpperCase() : DEFAULT_THEME[[1, 0, 3, 2][i] ?? i]!;
  });
  return [fileOrder[1]!, fileOrder[0]!, fileOrder[3]!, fileOrder[2]!, ...fileOrder.slice(4)];
}

function findFirst(el: XmlElement, name: string): XmlElement | undefined {
  for (const c of el.children) {
    if (c.name === name) return c;
    const d = findFirst(c, name);
    if (d) return d;
  }
  return undefined;
}

// ---------------------------------------------------------------- tint (HLS lightness)
/*
 * Excel applies a tint to a colour's HLS lightness (ECMA-376 Part 1, 18.8.19):
 *   lum' = lum * (1 + tint)                          for tint < 0
 *   lum' = lum * (1 - tint) + (HLSMAX - HLSMAX*(1 - tint))  for tint > 0
 * Chromatic colours go through the integer HLS conversion with HLSMAX = 240 (the Windows
 * ColorRGBToHLS / ColorHLSToRGB algorithm), lum' truncated: this reproduces Excel's palette
 * exactly (accent 1 #4472C4 at +80% → #D9E1F2, +40% → #8EA9DB, −25% → #305496). Greys
 * (no saturation) use lum' × 255 rounded (white −15% → #D9D9D9, black +50% → #7F7F7F).
 */
const HLSMAX = 240;
const RGBMAX = 255;

function rgbToHls240(R: number, G: number, B: number): [number, number, number] {
  const cMax = Math.max(R, G, B), cMin = Math.min(R, G, B);
  const L = Math.floor(((cMax + cMin) * HLSMAX + RGBMAX) / (2 * RGBMAX));
  if (cMax === cMin) return [(HLSMAX * 2) / 3, L, 0];
  const d = cMax - cMin;
  const S = L <= HLSMAX / 2 ? Math.floor((d * HLSMAX + Math.floor((cMax + cMin) / 2)) / (cMax + cMin)) : Math.floor((d * HLSMAX + Math.floor((2 * RGBMAX - cMax - cMin) / 2)) / (2 * RGBMAX - cMax - cMin));
  const delta = (x: number) => Math.floor(((cMax - x) * (HLSMAX / 6) + Math.floor(d / 2)) / d);
  const Rd = delta(R), Gd = delta(G), Bd = delta(B);
  let H = R === cMax ? Bd - Gd : G === cMax ? HLSMAX / 3 + Rd - Bd : (2 * HLSMAX) / 3 + Gd - Rd;
  if (H < 0) H += HLSMAX;
  if (H > HLSMAX) H -= HLSMAX;
  return [H, L, S];
}

function hueToRgb240(n1: number, n2: number, hue: number): number {
  if (hue < 0) hue += HLSMAX;
  if (hue > HLSMAX) hue -= HLSMAX;
  if (hue < HLSMAX / 6) return n1 + Math.floor(((n2 - n1) * hue + HLSMAX / 12) / (HLSMAX / 6));
  if (hue < HLSMAX / 2) return n2;
  if (hue < (HLSMAX * 2) / 3) return n1 + Math.floor(((n2 - n1) * ((HLSMAX * 2) / 3 - hue) + HLSMAX / 12) / (HLSMAX / 6));
  return n1;
}

function hlsToRgb240(H: number, L: number, S: number): [number, number, number] {
  const m2 = L <= HLSMAX / 2 ? Math.floor((L * (HLSMAX + S) + HLSMAX / 2) / HLSMAX) : L + S - Math.floor((L * S + HLSMAX / 2) / HLSMAX);
  const m1 = 2 * L - m2;
  const ch = (h: number) => Math.floor((hueToRgb240(m1, m2, h) * RGBMAX + HLSMAX / 2) / HLSMAX);
  return [ch(H + HLSMAX / 3), ch(H), ch(H - HLSMAX / 3)];
}

const hex2 = (x: number) => Math.max(0, Math.min(255, Math.round(x * 255))).toString(16).toUpperCase().padStart(2, '0');
const hexByte = (n: number) => Math.max(0, Math.min(255, n)).toString(16).toUpperCase().padStart(2, '0');

const tintLum = (lum: number, max: number, tint: number) => (tint < 0 ? lum * (1 + tint) : lum * (1 - tint) + (max - max * (1 - tint)));

/** Apply an Excel tint (−1..1) to "#RRGGBB". */
export function applyTint(color: string, tint: number): string {
  if (!tint) return color;
  const n = parseInt(color.slice(1), 16);
  const R = (n >> 16) & 255, G = (n >> 8) & 255, B = n & 255;
  if (R === G && G === B) {
    const l = Math.max(0, Math.min(1, tintLum(R / 255, 1, tint)));
    const v = hex2(l);
    return '#' + v + v + v;
  }
  const [H, L, S] = rgbToHls240(R, G, B);
  const L2 = Math.max(0, Math.min(HLSMAX, Math.floor(tintLum(L, HLSMAX, tint))));
  const [r, g, b] = hlsToRgb240(H, L2, S);
  return '#' + hexByte(r) + hexByte(g) + hexByte(b);
}

export type ColorRole = 'font' | 'fill' | 'border';

/** Resolve a CT_Color element (rgb / theme / indexed / auto, with optional tint). */
export function resolveColor(el: XmlElement | undefined, ctx: ColorContext, role: ColorRole): string | undefined {
  if (!el) return undefined;
  const a = el.attrs;
  let base: string | undefined;
  if (a.rgb !== undefined) {
    const m = /^(?:[0-9A-Fa-f]{2})?([0-9A-Fa-f]{6})$/.exec(a.rgb.trim());
    base = m ? '#' + m[1]!.toUpperCase() : undefined;
  } else if (a.theme !== undefined) {
    base = ctx.theme[Number(a.theme)];
  } else if (a.indexed !== undefined) {
    const i = Number(a.indexed);
    // 64 = system foreground (window text, black), 65 = system background (window, white).
    if (i === 64) base = '#000000';
    else if (i === 65) base = '#FFFFFF';
    else base = ctx.indexed[i] ?? DEFAULT_INDEXED[i];
  } else if (/^(1|true)$/i.test(a.auto ?? '')) {
    base = role === 'fill' ? undefined : '#000000';
  }
  if (!base) return undefined;
  const tint = a.tint !== undefined ? Number(a.tint) : 0;
  return Number.isFinite(tint) && tint !== 0 ? applyTint(base, tint) : base;
}

/** a over b with `alpha` of a (for degraded pattern fills). */
function mix(a: string, b: string, alpha: number): string {
  const x = parseInt(a.slice(1), 16), y = parseInt(b.slice(1), 16);
  const ch = (sh: number) => (((x >> sh) & 255) * alpha + ((y >> sh) & 255) * (1 - alpha)) / 255;
  return '#' + hex2(ch(16)) + hex2(ch(8)) + hex2(ch(0));
}

/** Ink density of Excel's pattern fills, for reducing a pattern to one colour. */
const PATTERN_DENSITY: Record<string, number> = {
  gray0625: 0.0625, gray125: 0.125, lightGray: 0.25, mediumGray: 0.5, darkGray: 0.75,
  darkHorizontal: 0.5, darkVertical: 0.5, darkDown: 0.5, darkUp: 0.5, darkGrid: 0.5, darkTrellis: 0.75,
  lightHorizontal: 0.25, lightVertical: 0.25, lightDown: 0.25, lightUp: 0.25, lightGrid: 0.4375, lightTrellis: 0.375,
};

/**
 * A fill as one colour. Solid: the foreground colour (cell styles) or background colour
 * (differential styles, where Excel keeps a solid fill's colour in bgColor). Patterns:
 * foreground mixed over background at the pattern's ink density. Gradients: first stop.
 */
export function resolveFill(fill: XmlElement | undefined, ctx: ColorContext, differential: boolean): string | undefined {
  if (!fill) return undefined;
  const pf = child(fill, 'patternFill');
  if (pf) {
    const type = pf.attrs.patternType ?? (differential ? 'solid' : 'none');
    if (type === 'none') return undefined;
    const fg = resolveColor(child(pf, 'fgColor'), ctx, 'fill');
    const bg = resolveColor(child(pf, 'bgColor'), ctx, 'fill');
    if (type === 'solid') return differential ? bg ?? fg : fg ?? '#000000';
    const density = PATTERN_DENSITY[type] ?? 0.5;
    return mix(fg ?? '#000000', bg ?? '#FFFFFF', density);
  }
  const gf = child(fill, 'gradientFill');
  if (gf) {
    const stops = children(gf, 'stop').sort((a, b) => Number(a.attrs.position ?? 0) - Number(b.attrs.position ?? 0));
    return resolveColor(child(stops[0], 'color'), ctx, 'fill');
  }
  return undefined;
}

const on = (el: XmlElement | undefined) => !!el && !/^(0|false)$/i.test(el.attrs.val ?? '1');

export function resolveFont(f: XmlElement | undefined, ctx: ColorContext): FontStyle {
  const out: FontStyle = {};
  if (!f) return out;
  const name = child(f, 'name')?.attrs.val;
  if (name) out.name = name;
  const sz = Number(child(f, 'sz')?.attrs.val);
  if (Number.isFinite(sz) && sz > 0) out.size = sz;
  if (child(f, 'b')) out.bold = on(child(f, 'b'));
  if (child(f, 'i')) out.italic = on(child(f, 'i'));
  if (child(f, 'strike')) out.strike = on(child(f, 'strike'));
  const u = child(f, 'u');
  if (u) {
    const v = u.attrs.val ?? 'single';
    if (v === 'single' || v === 'double' || v === 'singleAccounting' || v === 'doubleAccounting') out.underline = v;
  }
  const color = resolveColor(child(f, 'color'), ctx, 'font');
  if (color) out.color = color;
  return out;
}

const LINE_STYLES = new Set<BorderLineStyle>(['thin', 'medium', 'thick', 'double', 'hair', 'dotted', 'dashed', 'dashDot', 'dashDotDot', 'mediumDashed', 'mediumDashDot', 'mediumDashDotDot', 'slantDashDot']);

export function resolveBorder(b: XmlElement | undefined, ctx: ColorContext): CellStyle['border'] | undefined {
  if (!b) return undefined;
  const side = (...names: string[]): BorderSide | undefined => {
    for (const n of names) {
      const el = child(b, n);
      const style = el?.attrs.style as BorderLineStyle | undefined;
      if (el && style && LINE_STYLES.has(style)) return { style, color: resolveColor(child(el, 'color'), ctx, 'border') ?? '#000000' };
    }
    return undefined;
  };
  const out: NonNullable<CellStyle['border']> = {};
  const l = side('left', 'start'), r = side('right', 'end'), t = side('top'), bo = side('bottom');
  if (t) out.top = t;
  if (r) out.right = r;
  if (bo) out.bottom = bo;
  if (l) out.left = l;
  return Object.keys(out).length ? out : undefined;
}

function applyAlignment(al: XmlElement | undefined, st: CellStyle): void {
  if (!al) return;
  const h = al.attrs.horizontal;
  if (h && ['general', 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'].includes(h)) st.hAlign = h as CellStyle['hAlign'];
  const v = al.attrs.vertical;
  if (v && ['top', 'center', 'bottom', 'justify', 'distributed'].includes(v)) st.vAlign = v as CellStyle['vAlign'];
  if (/^(1|true)$/i.test(al.attrs.wrapText ?? '')) st.wrap = true;
  const ind = Number(al.attrs.indent ?? 0);
  if (Number.isFinite(ind) && ind > 0) st.indent = ind;
  if (/^(1|true)$/i.test(al.attrs.shrinkToFit ?? '')) st.shrinkToFit = true;
}

// ---------------------------------------------------------------- style sheet
export interface StyleSheet {
  ctx: ColorContext;
  /** cellXfs, resolved. */
  xfs: CellStyle[];
  dxfs: CellStyle[];
  defaultFont: { name: string; size: number; color: string };
  maxDigitWidthPx: number;
  /** Custom table styles: name (lower case) → element type → dxf id. */
  tableStyles: Map<string, Map<string, number>>;
  /** Workbook-wide formatting that is only approximated (pattern/gradient fills, rotation, diagonal borders). */
  notes: string[];
}

/** Width of the digits 0-9 as a fraction of the em, for fonts Excel files commonly use. */
const DIGIT_EM: Record<string, number> = {
  calibri: 0.507, 'calibri light': 0.507, arial: 0.556, helvetica: 0.556, 'helvetica neue': 0.556, 'arial narrow': 0.456,
  geneva: 0.6, verdana: 0.636, tahoma: 0.546, 'times new roman': 0.5, times: 0.5, cambria: 0.555, garamond: 0.5,
  'courier new': 0.6, courier: 0.6, consolas: 0.55, 'segoe ui': 0.55, aptos: 0.55, 'aptos narrow': 0.5, georgia: 0.6,
  'trebuchet ms': 0.524, 'century gothic': 0.552, 'franklin gothic book': 0.5, 'lucida grande': 0.63,
};

/**
 * Maximum digit width in pixels at 96 dpi (Excel's column-width unit). Excel measures the
 * installed font; this uses the digit advance of common fonts (Calibri 11 and Arial 10 give
 * Excel's 7 px), and 0.55 em for fonts not in the table.
 */
export function maxDigitWidth(name: string, sizePt: number): number {
  const em = DIGIT_EM[name.trim().toLowerCase()] ?? 0.55;
  return Math.max(1, Math.round(((sizePt * 96) / 72) * em));
}

export function readStyleSheet(stylesXml: string | undefined, themeXml: string | undefined): StyleSheet {
  const ctx: ColorContext = { theme: parseTheme(themeXml), indexed: [...DEFAULT_INDEXED] };
  const empty: StyleSheet = { ctx, xfs: [{}], dxfs: [], defaultFont: { name: 'Calibri', size: 11, color: '#000000' }, maxDigitWidthPx: 7, tableStyles: new Map(), notes: [] };
  if (!stylesXml) return empty;
  const ss = child(parseXml(stylesXml), 'styleSheet');
  if (!ss) return empty;
  const idx = children(child(child(ss, 'colors'), 'indexedColors'), 'rgbColor');
  idx.forEach((c, i) => {
    const m = /^(?:[0-9A-Fa-f]{2})?([0-9A-Fa-f]{6})$/.exec((c.attrs.rgb ?? '').trim());
    if (m) ctx.indexed[i] = '#' + m[1]!.toUpperCase();
  });
  const fonts = children(child(ss, 'fonts'), 'font').map((f) => resolveFont(f, ctx));
  const fillEls = children(child(ss, 'fills'), 'fill');
  const fills = fillEls.map((f) => resolveFill(f, ctx, false));
  // Fills that are reduced to one colour: patterns other than solid, and gradients.
  const approxFill = fillEls.map((f) => {
    const pt = child(f, 'patternFill')?.attrs.patternType;
    return !!child(f, 'gradientFill') || (pt !== undefined && pt !== 'none' && pt !== 'solid');
  });
  const borderEls = children(child(ss, 'borders'), 'border');
  const borders = borderEls.map((b) => resolveBorder(b, ctx));
  const diagonal = borderEls.map((b) => !!child(b, 'diagonal')?.attrs.style && (/^(1|true)$/i.test(b.attrs.diagonalUp ?? '') || /^(1|true)$/i.test(b.attrs.diagonalDown ?? '')));
  const styleXfs = children(child(ss, 'cellStyleXfs'), 'xf');
  const baseFont = fonts[Number(styleXfs[0]?.attrs.fontId ?? 0)] ?? fonts[0] ?? {};
  const defaultFont = { name: baseFont.name ?? 'Calibri', size: baseFont.size ?? 11, color: baseFont.color ?? '#000000' };
  let approxFills = 0, rotated = 0, diagonals = 0;
  const xfs = children(child(ss, 'cellXfs'), 'xf').map((xf) => {
    const st: CellStyle = {};
    if (approxFill[Number(xf.attrs.fillId ?? 0)]) approxFills++;
    if (diagonal[Number(xf.attrs.borderId ?? 0)]) diagonals++;
    const rot = Number(child(xf, 'alignment')?.attrs.textRotation ?? 0);
    if (rot) rotated++;
    const font = fonts[Number(xf.attrs.fontId ?? 0)];
    if (font && Object.keys(font).length) st.font = { ...font };
    const fill = fills[Number(xf.attrs.fillId ?? 0)];
    if (fill) st.fill = fill;
    const border = borders[Number(xf.attrs.borderId ?? 0)];
    if (border) st.border = border;
    applyAlignment(child(xf, 'alignment'), st);
    return st;
  });
  if (!xfs.length) xfs.push(defaultFont ? { font: { ...defaultFont } } : {});
  const dxfs = children(child(ss, 'dxfs'), 'dxf').map((d) => {
    const st: CellStyle = {};
    const f = child(d, 'font');
    if (f) {
      const font = resolveFont(f, ctx);
      // A differential font only carries what the rule changes; Excel ignores name/size in conditional formats.
      delete font.name;
      delete font.size;
      if (Object.keys(font).length) st.font = font;
    }
    const fill = resolveFill(child(d, 'fill'), ctx, true);
    if (fill) st.fill = fill;
    const border = resolveBorder(child(d, 'border'), ctx);
    if (border) st.border = border;
    applyAlignment(child(d, 'alignment'), st);
    return st;
  });
  const tableStyles = new Map<string, Map<string, number>>();
  for (const ts of children(child(ss, 'tableStyles'), 'tableStyle')) {
    const m = new Map<string, number>();
    for (const e of children(ts, 'tableStyleElement')) if (e.attrs.type && e.attrs.dxfId !== undefined) m.set(e.attrs.type, Number(e.attrs.dxfId));
    if (ts.attrs.name) tableStyles.set(ts.attrs.name.toLowerCase(), m);
  }
  const notes: string[] = [];
  if (approxFills) notes.push(`${approxFills} cell style${approxFills === 1 ? ' uses a pattern or gradient fill' : 's use pattern or gradient fills'}; each is shown as one solid colour`);
  if (rotated) notes.push(`${rotated} cell style${rotated === 1 ? ' rotates' : 's rotate'} text; shown horizontal`);
  if (diagonals) notes.push(`${diagonals} cell style${diagonals === 1 ? ' has' : 's have'} diagonal borders; not drawn`);
  return { ctx, xfs, dxfs, defaultFont, maxDigitWidthPx: maxDigitWidth(defaultFont.name, defaultFont.size), tableStyles, notes };
}

// ---------------------------------------------------------------- geometry
/** Excel column width (characters, as stored in <col width>) to pixels: trunc(((256w + trunc(128/mdw))/256) * mdw). */
export function colWidthToPx(width: number, mdw: number): number {
  return Math.max(0, Math.trunc(((256 * width + Math.trunc(128 / mdw)) / 256) * mdw));
}

/** Default column width: baseColWidth characters plus 5 px padding, rounded up to a multiple of 8 px. */
export function defaultColWidthPx(layout: RawLayout, mdw: number): number {
  if (layout.defaultColWidth !== undefined) return colWidthToPx(layout.defaultColWidth, mdw);
  const base = layout.baseColWidth ?? 8;
  return Math.ceil((base * mdw + 5) / 8) * 8;
}

/** Points to pixels at 96 dpi. */
export const ptToPx = (pt: number) => Math.round((pt * 96) / 72);

/**
 * Excel's default row height in points when the sheet does not record one (it almost always
 * does): Calibri 11 → 15, Arial 10 → 12.75; other fonts ≈ 1.3 × size rounded to 0.75 pt.
 */
export function defaultRowHeightPt(name: string, sizePt: number): number {
  const n = name.trim().toLowerCase();
  if ((n === 'calibri' || n === 'aptos narrow' || n === 'aptos') && sizePt === 11) return 15;
  if (n === 'arial' && sizePt === 10) return 12.75;
  return Math.round((sizePt * 1.3) / 0.75) * 0.75;
}

export function sheetLayoutOf(name: string, layout: RawLayout, styles: StyleSheet): SheetLayout {
  const mdw = styles.maxDigitWidthPx;
  const colWidths: Array<[number, number, number]> = [];
  const hiddenCols: Array<[number, number]> = [];
  for (const c of layout.cols) {
    if (c.width !== undefined) colWidths.push([c.min, c.max, colWidthToPx(c.width, mdw)]);
    if (c.hidden || (c.width !== undefined && c.width === 0)) hiddenCols.push([c.min, c.max]);
  }
  const rowHeights: Array<[number, number]> = [];
  const hiddenRows: number[] = [];
  for (const [r, info] of [...layout.rows].sort((a, b) => a[0] - b[0])) {
    if (info.ht !== undefined) rowHeights.push([r, ptToPx(info.ht)]);
    if (info.hidden || info.ht === 0) hiddenRows.push(r);
  }
  const frozen = layout.pane && (layout.pane.state === 'frozen' || layout.pane.state === 'frozenSplit');
  return {
    sheet: name,
    defaultColWidthPx: defaultColWidthPx(layout, mdw),
    defaultRowHeightPx: ptToPx(layout.defaultRowHeight ?? defaultRowHeightPt(styles.defaultFont.name, styles.defaultFont.size)),
    colWidths,
    rowHeights,
    hiddenCols,
    hiddenRows,
    merges: layout.merges.filter((m) => {
      try {
        parseArea(m);
        return true;
      } catch {
        return false;
      }
    }),
    frozenRows: frozen ? Math.max(0, Math.round(layout.pane!.ySplit)) : 0,
    frozenCols: frozen ? Math.max(0, Math.round(layout.pane!.xSplit)) : 0,
    showGridLines: layout.showGridLines,
    tabColor: resolveColor(layout.tabColor, styles.ctx, 'fill') ?? null,
  };
}

