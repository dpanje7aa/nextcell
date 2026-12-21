/**
 * Workbook cell formatting → CSS for the sheet views. Pure functions (unit tested):
 * the grid passes a cell, its style from the workbook's style table, its live
 * conditional format and the borders it should draw, and gets inline CSS back.
 */
import type { BorderSide, CellData, CellStyle, ConditionalCellFormat, WorkbookStyles } from '@shared/ipc';

/** Points → CSS px (the column widths from calc-core use the same 96 dpi basis). */
export const PT_PX = 96 / 72;

/** Lay a differential style (conditional format) over a cell style: members it sets win. */
export function overlayStyle(base: CellStyle | undefined, over: CellStyle | undefined): CellStyle {
  if (!over) return base ?? {};
  const out: CellStyle = { ...(base ?? {}) };
  if (over.fill) out.fill = over.fill;
  if (over.font) out.font = { ...(base?.font ?? {}), ...over.font };
  if (over.border) out.border = { ...(base?.border ?? {}), ...over.border };
  if (over.hAlign) out.hAlign = over.hAlign;
  if (over.vAlign) out.vAlign = over.vAlign;
  if (over.wrap !== undefined) out.wrap = over.wrap;
  if (over.indent !== undefined) out.indent = over.indent;
  return out;
}

/** The cell's style with its conditional formats applied (dxfs in order, then a colour-scale fill). */
export function effectiveStyle(table: WorkbookStyles, id: number | undefined, cf: ConditionalCellFormat | undefined): CellStyle {
  let s: CellStyle = (id !== undefined ? table.styles[id] : undefined) ?? table.styles[0] ?? {};
  for (const d of cf?.dxfs ?? []) s = overlayStyle(s, table.dxfs[d]);
  if (cf?.fill) s = { ...s, fill: cf.fill };
  return s;
}

const FALLBACK_FONTS: Record<string, string> = {
  calibri: '"Carlito"',
  cambria: '"Caladea", Georgia',
  arial: '"Liberation Sans", Helvetica',
  'times new roman': '"Liberation Serif", Times',
  times: '"Times New Roman", "Liberation Serif"',
  geneva: 'Verdana, Arial',
  aptos: '"Calibri", "Carlito"',
  verdana: 'Geneva',
  helv: 'Helvetica, Arial',
};

/** CSS font-family: the workbook's font, its usual metric-compatible substitutes, then the system UI font. */
export function fontFamily(name: string | undefined): string {
  if (!name) return 'var(--sheet-font)';
  const quoted = `"${name.replace(/["\\]/g, '')}"`;
  const alt = FALLBACK_FONTS[name.toLowerCase()];
  return `${quoted}, ${alt ? `${alt}, ` : ''}var(--sheet-font)`;
}

function sideWidth(b: BorderSide): number {
  switch (b.style) {
    case 'medium': case 'mediumDashed': case 'mediumDashDot': case 'mediumDashDotDot': case 'slantDashDot': return 2;
    case 'thick': case 'double': return 3;
    default: return 1;
  }
}

/**
 * Inset box-shadows drawing borders inside the cell box (so neighbouring cells never draw
 * the same edge twice: the grid gives each cell only its right and bottom edges, plus top
 * and left on the first row and column). Dashed and dotted lines are drawn solid.
 */
export function borderShadows(b: { top?: BorderSide; right?: BorderSide; bottom?: BorderSide; left?: BorderSide }, surface = '#FFFFFF'): string[] {
  const out: string[] = [];
  const side = (s: BorderSide | undefined, dx: number, dy: number) => {
    if (!s) return;
    const w = sideWidth(s);
    if (s.style === 'double') {
      // Two 1px lines with a 1px gap: shadows listed first are drawn on top.
      out.push(`inset ${dx}px ${dy}px 0 0 ${s.color}`, `inset ${dx * 2}px ${dy * 2}px 0 0 ${surface}`, `inset ${dx * 3}px ${dy * 3}px 0 0 ${s.color}`);
      return;
    }
    out.push(`inset ${dx * w}px ${dy * w}px 0 0 ${s.color}`);
  };
  side(b.top, 0, 1);
  side(b.bottom, 0, -1);
  side(b.left, 1, 0);
  side(b.right, -1, 0);
  return out;
}

export interface CellCssOptions {
  table: WorkbookStyles;
  /** Borders this cell draws (already resolved against neighbours). */
  borders?: { top?: BorderSide; right?: BorderSide; bottom?: BorderSide; left?: BorderSide };
  /** Text may run into the empty cell to the right (Excel overflow). */
  overflow?: boolean;
}

export interface CellCss {
  style: Record<string, string>;
  /** Cell text should not be shown (data bar / icon set with showValue off). */
  hideText: boolean;
}

/** Horizontal alignment of the cell's content, with Excel's General rule (numbers right, logicals/errors centred). */
export function textAlign(cell: CellData | undefined, s: CellStyle): 'left' | 'center' | 'right' | 'justify' {
  switch (s.hAlign) {
    case 'left': case 'fill': return 'left';
    case 'center': case 'centerContinuous': case 'distributed': return 'center';
    case 'right': return 'right';
    case 'justify': return 'justify';
    default:
      if (!cell) return 'left';
      if (cell.type === 'number') return 'right';
      if (cell.type === 'boolean' || cell.type === 'error') return 'center';
      return 'left';
  }
}

export function cellCss(cell: CellData | undefined, s: CellStyle, cf: ConditionalCellFormat | undefined, o: CellCssOptions): CellCss {
  const st: Record<string, string> = {};
  const font = s.font ?? {};
  const def = o.table.defaultFont;
  if (s.fill) st.backgroundColor = s.fill;
  st.color = cell?.formatColor ?? font.color ?? def.color ?? '#000000';
  st.fontFamily = fontFamily(font.name ?? def.name);
  st.fontSize = `${((font.size ?? def.size ?? 11) * PT_PX).toFixed(2)}px`;
  if (font.bold) st.fontWeight = '700';
  if (font.italic) st.fontStyle = 'italic';
  const deco: string[] = [];
  if (font.underline) deco.push(font.underline.startsWith('double') ? 'underline double' : 'underline');
  if (font.strike) deco.push('line-through');
  if (deco.length) st.textDecoration = deco.join(' ');
  const h = textAlign(cell, s);
  st.justifyContent = h === 'right' ? 'flex-end' : h === 'center' ? 'center' : 'flex-start';
  st.textAlign = h;
  st.alignItems = s.vAlign === 'top' ? 'flex-start' : s.vAlign === 'center' || s.vAlign === 'distributed' || s.vAlign === 'justify' ? 'center' : 'flex-end';
  if (s.wrap) {
    st.whiteSpace = 'normal';
    st.overflowWrap = 'anywhere';
  } else if (o.overflow) st.overflow = 'visible';
  if (s.indent) {
    const pad = `${Math.round(s.indent * 3 * o.table.maxDigitWidthPx) + 3}px`;
    if (h === 'right') st.paddingRight = pad;
    else st.paddingLeft = pad;
  }
  const images: string[] = [];
  const sizes: string[] = [];
  const positions: string[] = [];
  let hideText = false;
  if (cf?.icon) {
    const uri = iconDataUri(cf.icon.set, cf.icon.index);
    if (uri) {
      images.push(`url("${uri}")`);
      sizes.push('14px 14px');
      positions.push('3px center');
      if (cf.icon.showValue) st.paddingLeft = '20px';
      else hideText = true;
    }
  }
  if (cf?.dataBar) {
    const pct = Math.max(0, Math.min(100, cf.dataBar.fraction * 100));
    const c = cf.dataBar.color;
    images.push(cf.dataBar.gradient ? `linear-gradient(90deg, ${c} 0%, color-mix(in srgb, ${c} 15%, #FFFFFF) 100%)` : `linear-gradient(${c}, ${c})`);
    sizes.push(`${pct.toFixed(2)}% calc(100% - 4px)`);
    positions.push('left 1px center');
    if (!cf.dataBar.showValue) hideText = true;
  }
  if (images.length) {
    st.backgroundImage = images.join(', ');
    st.backgroundSize = sizes.join(', ');
    st.backgroundPosition = positions.join(', ');
    st.backgroundRepeat = 'no-repeat';
  }
  if (hideText) st.color = 'transparent';
  const shadows = o.borders ? borderShadows(o.borders, s.fill ?? '#FFFFFF') : [];
  st.boxShadow = shadows.length ? shadows.join(', ') : 'none';
  return { style: st, hideText };
}

// ---------------------------------------------------------------- icon sets
const GREEN = '#1E9E4A';
const YELLOW = '#F2B705';
const RED = '#D9302C';
const GRAY = '#7F7F7F';
const BLACK = '#262626';

const svg = (body: string) => `data:image/svg+xml,${encodeURIComponent(`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 16 16">${body}</svg>`)}`;
const arrow = (dir: 'up' | 'upRight' | 'right' | 'downRight' | 'down', color: string) => {
  const rot = { up: 0, upRight: 45, right: 90, downRight: 135, down: 180 }[dir];
  return svg(`<g transform="rotate(${rot} 8 8)"><path d="M8 1.5 L14 8 H10 V14.5 H6 V8 H2 Z" fill="${color}"/></g>`);
};
const circle = (color: string) => svg(`<circle cx="8" cy="8" r="6.5" fill="${color}" stroke="#00000033" stroke-width="0.8"/>`);
const flag = (color: string) => svg(`<path d="M3 1.5 V15" stroke="${BLACK}" stroke-width="1.4"/><path d="M3.7 2 H13 L10.5 5.5 L13 9 H3.7 Z" fill="${color}"/>`);
const triangle = (color: string) => svg(`<path d="M8 1.5 L15 14 H1 Z" fill="${color}"/>`);
const diamond = (color: string) => svg(`<path d="M8 1 L15 8 L8 15 L1 8 Z" fill="${color}"/>`);
const check = (color: string, ring: boolean) =>
  svg(`${ring ? `<circle cx="8" cy="8" r="7" fill="${color}"/>` : ''}<path d="M4 8.5 L7 11.2 L12.2 5" fill="none" stroke="${ring ? '#FFFFFF' : color}" stroke-width="2.2" stroke-linecap="round"/>`);
const bang = (color: string, ring: boolean) =>
  svg(`${ring ? `<circle cx="8" cy="8" r="7" fill="${color}"/>` : ''}<path d="M8 3.5 V9.2" stroke="${ring ? '#FFFFFF' : color}" stroke-width="2.2" stroke-linecap="round"/><circle cx="8" cy="12.2" r="1.3" fill="${ring ? '#FFFFFF' : color}"/>`);
const cross = (color: string, ring: boolean) =>
  svg(`${ring ? `<circle cx="8" cy="8" r="7" fill="${color}"/>` : ''}<path d="M5 5 L11 11 M11 5 L5 11" stroke="${ring ? '#FFFFFF' : color}" stroke-width="2.2" stroke-linecap="round"/>`);
const bars = (n: number) =>
  svg([0, 1, 2, 3].map((i) => `<rect x="${1.5 + i * 3.4}" y="${11 - i * 3}" width="2.6" height="${3.5 + i * 3}" fill="${i < n ? '#2F6EBA' : '#C9C9C9'}"/>`).join(''));
const quarter = (q: number) => {
  if (q === 0) return svg(`<circle cx="8" cy="8" r="6.5" fill="#FFFFFF" stroke="${BLACK}" stroke-width="1"/>`);
  if (q === 4) return svg(`<circle cx="8" cy="8" r="6.5" fill="${BLACK}"/>`);
  const a = (q / 4) * 2 * Math.PI;
  const x = 8 + 6.5 * Math.sin(a), y = 8 - 6.5 * Math.cos(a);
  return svg(`<circle cx="8" cy="8" r="6.5" fill="#FFFFFF" stroke="${BLACK}" stroke-width="1"/><path d="M8 8 V1.5 A6.5 6.5 0 ${q > 2 ? 1 : 0} 1 ${x.toFixed(2)} ${y.toFixed(2)} Z" fill="${BLACK}"/>`);
};

/** Icons from lowest band (index 0) to highest, per standard set. */
const ICONS: Record<string, () => string[]> = {
  '3Arrows': () => [arrow('down', RED), arrow('right', YELLOW), arrow('up', GREEN)],
  '3ArrowsGray': () => [arrow('down', GRAY), arrow('right', GRAY), arrow('up', GRAY)],
  '3Flags': () => [flag(RED), flag(YELLOW), flag(GREEN)],
  '3TrafficLights1': () => [circle(RED), circle(YELLOW), circle(GREEN)],
  '3TrafficLights2': () => [circle(RED), circle(YELLOW), circle(GREEN)],
  '3Signs': () => [diamond(RED), triangle(YELLOW), circle(GREEN)],
  '3Symbols': () => [cross(RED, true), bang(YELLOW, true), check(GREEN, true)],
  '3Symbols2': () => [cross(RED, false), bang(YELLOW, false), check(GREEN, false)],
  '4Arrows': () => [arrow('down', RED), arrow('downRight', YELLOW), arrow('upRight', YELLOW), arrow('up', GREEN)],
  '4ArrowsGray': () => [arrow('down', GRAY), arrow('downRight', GRAY), arrow('upRight', GRAY), arrow('up', GRAY)],
  '4RedToBlack': () => [circle(BLACK), circle(GRAY), circle('#F4A3A3'), circle(RED)],
  '4Rating': () => [bars(1), bars(2), bars(3), bars(4)],
  '4TrafficLights': () => [circle(BLACK), circle(RED), circle(YELLOW), circle(GREEN)],
  '5Arrows': () => [arrow('down', RED), arrow('downRight', YELLOW), arrow('right', YELLOW), arrow('upRight', YELLOW), arrow('up', GREEN)],
  '5ArrowsGray': () => [arrow('down', GRAY), arrow('downRight', GRAY), arrow('right', GRAY), arrow('upRight', GRAY), arrow('up', GRAY)],
  '5Rating': () => [bars(0), bars(1), bars(2), bars(3), bars(4)],
  '5Quarters': () => [quarter(0), quarter(1), quarter(2), quarter(3), quarter(4)],
};
const iconCache = new Map<string, string[]>();

/** Data URI of a standard icon (index 0 = lowest band); null for an unknown set or index. */
export function iconDataUri(set: string, index: number): string | null {
  let list = iconCache.get(set);
  if (!list) {
    const make = ICONS[set];
    if (!make) return null;
    list = make();
    iconCache.set(set, list);
  }
  return list[index] ?? null;
}
