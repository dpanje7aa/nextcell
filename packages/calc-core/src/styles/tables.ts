/**
 * Table styles (<tableStyleInfo>): the built-in styles NextCell reproduces, custom styles
 * from styles.xml, and how a table's look combines with a cell's own style.
 */
import type { BorderSide, CellStyle } from '../contract.js';
import type { RawTable } from '../xlsx/reader.js';
import { applyTint, type ColorContext, type StyleSheet } from '../xlsx/styles.js';
import { parseArea } from '../refs.js';

export interface TableLook {
  header?: CellStyle;
  total?: CellStyle;
  stripe1?: CellStyle;
  stripe2?: CellStyle;
  colStripe1?: CellStyle;
  colStripe2?: CellStyle;
  firstColumn?: CellStyle;
  lastColumn?: CellStyle;
  whole?: CellStyle;
  /** Line around the whole table. */
  outline?: BorderSide;
  /** Line under the header row. */
  headerBottom?: BorderSide;
  /** Lines between body rows. */
  innerH?: BorderSide;
}

const TINT_80 = 0.7999816888943144;

/**
 * Built-in looks NextCell reproduces (header and band colours of Excel's presets):
 * - TableStyleLight1-7: bold header with an accent line under it, bands in the accent 80% lighter, accent lines at top and bottom.
 * - TableStyleLight8-14: header filled with the accent in bold white, accent outline.
 * - TableStyleLight15-21: bold header, bands in the accent 80% lighter, accent lines around and between rows.
 * - TableStyleMedium1-7: header filled with the accent in bold white, bands in the accent 80% lighter.
 * Style 1 of each group uses Text 1 (black) as its accent and grey bands.
 * Anything else returns null (reported; the header row is shown bold).
 */
export function builtinTableLook(name: string, ctx: ColorContext): TableLook | null {
  const m = /^TableStyle(Light|Medium)(\d+)$/i.exec(name);
  if (!m) return null;
  const group = m[1]!.toLowerCase();
  const n = Number(m[2]);
  const white = ctx.theme[0]!;
  const accentOf = (k: number) => (k === 0 ? ctx.theme[1]! : ctx.theme[3 + k]!);
  const bandOf = (k: number) => (k === 0 ? applyTint(white, -0.1499984740745262) : applyTint(accentOf(k), TINT_80));
  const line = (color: string): BorderSide => ({ style: 'thin', color });
  if (group === 'medium' && n >= 1 && n <= 7) {
    const k = n - 1;
    const accent = accentOf(k);
    return {
      header: { fill: accent, font: { bold: true, color: white } },
      stripe1: { fill: bandOf(k) },
      total: { font: { bold: true }, border: { top: { style: 'double', color: accent } } },
      firstColumn: { font: { bold: true } },
      lastColumn: { font: { bold: true } },
    };
  }
  if (group === 'light' && n >= 1 && n <= 21) {
    const k = (n - 1) % 7;
    const accent = accentOf(k);
    if (n <= 7)
      return { header: { font: { bold: true } }, headerBottom: line(accent), stripe1: { fill: bandOf(k) }, outline: line(accent), total: { font: { bold: true } }, firstColumn: { font: { bold: true } }, lastColumn: { font: { bold: true } } };
    if (n <= 14)
      return { header: { fill: accent, font: { bold: true, color: white } }, outline: line(accent), total: { font: { bold: true } }, firstColumn: { font: { bold: true } }, lastColumn: { font: { bold: true } } };
    return { header: { font: { bold: true } }, headerBottom: line(accent), stripe1: { fill: bandOf(k) }, outline: line(accent), innerH: line(accent), total: { font: { bold: true } }, firstColumn: { font: { bold: true } }, lastColumn: { font: { bold: true } } };
  }
  return null;
}

/** A custom table style defined in styles.xml (tableStyleElement → dxf). */
export function customTableLook(name: string, ss: StyleSheet): TableLook | null {
  const m = ss.tableStyles.get(name.toLowerCase());
  if (!m) return null;
  const dxf = (type: string) => {
    const id = m.get(type);
    return id !== undefined ? ss.dxfs[id] : undefined;
  };
  const whole = dxf('wholeTable');
  const look: TableLook = {
    whole: whole ? { ...whole, border: undefined } : undefined,
    header: dxf('headerRow'),
    total: dxf('totalRow'),
    stripe1: dxf('firstRowStripe'),
    stripe2: dxf('secondRowStripe'),
    colStripe1: dxf('firstColumnStripe'),
    colStripe2: dxf('secondColumnStripe'),
    firstColumn: dxf('firstColumn'),
    lastColumn: dxf('lastColumn'),
  };
  // wholeTable borders: left/right/top/bottom are the table's outline.
  if (whole?.border) look.outline = whole.border.top ?? whole.border.left ?? whole.border.bottom ?? whole.border.right;
  return look;
}

/** The table's look for one cell (row, col are 1-based sheet coordinates), or null outside the table. */
export function tableCellStyle(t: RawTable, look: TableLook, row: number, col: number): CellStyle | null {
  const a = parseArea(t.ref);
  if (row < a.r1 || row > a.r2 || col < a.c1 || col > a.c2) return null;
  const st = t.style;
  const bodyStart = a.r1 + t.headerRowCount;
  const bodyEnd = a.r2 - t.totalsRowCount;
  const layers: (CellStyle | undefined)[] = [look.whole];
  if (st?.showColumnStripes) layers.push((col - a.c1) % 2 === 0 ? look.colStripe1 : look.colStripe2);
  if (st?.showRowStripes && row >= bodyStart && row <= bodyEnd) layers.push((row - bodyStart) % 2 === 0 ? look.stripe1 : look.stripe2);
  if (st?.showFirstColumn && col === a.c1) layers.push(look.firstColumn);
  if (st?.showLastColumn && col === a.c2) layers.push(look.lastColumn);
  if (t.headerRowCount > 0 && row < bodyStart) layers.push(look.header);
  if (t.totalsRowCount > 0 && row > bodyEnd) layers.push(look.total);
  let out: CellStyle = {};
  for (const l of layers) if (l) out = overlay(out, l);
  const border: NonNullable<CellStyle['border']> = { ...out.border };
  if (look.outline) {
    if (row === a.r1) border.top ??= look.outline;
    if (row === a.r2) border.bottom ??= look.outline;
    if (col === a.c1) border.left ??= look.outline;
    if (col === a.c2) border.right ??= look.outline;
  }
  if (look.headerBottom && t.headerRowCount > 0 && row === bodyStart - 1) border.bottom = look.headerBottom;
  if (look.innerH && row >= bodyStart && row < bodyEnd) border.bottom ??= look.innerH;
  if (Object.keys(border).length) out.border = border;
  return out;
}

/** Lay `over` on top of `base` (members of `over` win). */
export function overlay(base: CellStyle, over: CellStyle): CellStyle {
  const out: CellStyle = { ...base };
  for (const [k, v] of Object.entries(over)) if (v !== undefined) (out as Record<string, unknown>)[k] = v;
  if (base.font || over.font) out.font = { ...base.font, ...over.font };
  if (base.border || over.border) out.border = { ...base.border, ...over.border };
  return out;
}

/**
 * A cell inside a table: the table's look applies wherever the cell's own style is still the
 * default (no fill, the default font colour, not bold, no border on that side), as in Excel
 * where direct formatting wins over the table style.
 */
export function applyTableStyle(cell: CellStyle, table: CellStyle, defaultFontColor: string): CellStyle {
  const out: CellStyle = { ...cell };
  if (table.fill && !cell.fill) out.fill = table.fill;
  if (table.font) {
    const f = { ...cell.font };
    if (table.font.color && (!f.color || f.color.toUpperCase() === defaultFontColor.toUpperCase())) f.color = table.font.color;
    if (table.font.bold && !f.bold) f.bold = true;
    if (table.font.italic && !f.italic) f.italic = true;
    out.font = f;
  }
  if (table.border) {
    const b = { ...cell.border };
    for (const k of ['top', 'right', 'bottom', 'left'] as const) if (table.border[k] && !b[k]) b[k] = table.border[k];
    out.border = b;
  }
  return out;
}
