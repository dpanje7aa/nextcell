/**
 * In-app formatting (WorkbookOp formatRange). A patch is stored per cell (later patches win per
 * property) and applied twice: to the engine's own cell style, which is what saveAs writes, and on
 * top of the style the independent reader resolved from the file, which is what the sheet views
 * draw. After a save the reader reads the engine's output, so both meet again.
 */
import type { BorderSide, CellStyle, StylePatch } from '../contract.js';
import type { EngineStylePatch } from '../engine/engine.js';

/** Border line styles the engine writes (contract name → engine name). */
const ENGINE_BORDER: Record<string, string> = {
  thin: 'thin', medium: 'medium', thick: 'thick', double: 'double', dotted: 'dotted',
};
const H_ALIGN = new Set(['general', 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed']);
const V_ALIGN = new Set(['top', 'center', 'bottom', 'justify', 'distributed']);
const COLOR = /^#[0-9A-Fa-f]{6}$/;
const SIDES = ['top', 'right', 'bottom', 'left'] as const;

function color(c: unknown, what: string): string {
  if (typeof c !== 'string' || !COLOR.test(c)) throw new Error(`${what} must be a colour like "#1F4E79", got ${JSON.stringify(c)}`);
  return c.toUpperCase();
}

function side(b: unknown, what: string): BorderSide | null {
  if (b === null) return null;
  const x = b as BorderSide;
  if (!x || typeof x !== 'object' || !ENGINE_BORDER[x.style]) throw new Error(`${what}: border style must be one of ${Object.keys(ENGINE_BORDER).join(', ')}`);
  return { style: x.style, color: x.color === undefined ? '#000000' : color(x.color, `${what} colour`) };
}

/** Validated, normalised copy of a patch (throws on anything the engine cannot write). */
export function normalisePatch(p: StylePatch): StylePatch {
  if (!p || typeof p !== 'object') throw new Error('style must be an object');
  const out: StylePatch = {};
  const known = new Set(['numberFormat', 'font', 'fill', 'border', 'hAlign', 'vAlign', 'wrap']);
  for (const k of Object.keys(p)) if (!known.has(k)) throw new Error(`Unknown style property "${k}" (supported: ${[...known].join(', ')})`);
  if (p.numberFormat !== undefined) {
    if (typeof p.numberFormat !== 'string' || !p.numberFormat.trim() || p.numberFormat.length > 255) throw new Error('numberFormat must be a non-empty Excel format code');
    out.numberFormat = p.numberFormat;
  }
  if (p.font !== undefined) {
    const f = p.font;
    if (!f || typeof f !== 'object') throw new Error('font must be an object');
    const o: NonNullable<StylePatch['font']> = {};
    for (const k of Object.keys(f)) if (!['name', 'size', 'bold', 'italic', 'underline', 'strike', 'color'].includes(k)) throw new Error(`Unknown font property "${k}"`);
    if (f.name !== undefined) {
      if (typeof f.name !== 'string' || !f.name.trim() || f.name.length > 64) throw new Error('font.name must be a font name');
      o.name = f.name.trim();
    }
    if (f.size !== undefined) {
      if (typeof f.size !== 'number' || !(f.size >= 1 && f.size <= 409)) throw new Error('font.size must be 1-409 points');
      o.size = f.size;
    }
    for (const k of ['bold', 'italic', 'underline', 'strike'] as const) {
      if (f[k] === undefined) continue;
      if (typeof f[k] !== 'boolean') throw new Error(`font.${k} must be true or false`);
      o[k] = f[k];
    }
    if (f.color !== undefined) o.color = f.color === null ? null : color(f.color, 'font.color');
    out.font = o;
  }
  if (p.fill !== undefined) out.fill = p.fill === null ? null : color(p.fill, 'fill');
  if (p.border !== undefined) {
    if (!p.border || typeof p.border !== 'object') throw new Error('border must be an object with top/right/bottom/left');
    const b: NonNullable<StylePatch['border']> = {};
    for (const k of Object.keys(p.border)) if (!(SIDES as readonly string[]).includes(k)) throw new Error(`Unknown border side "${k}"`);
    for (const s of SIDES) if (p.border[s] !== undefined) b[s] = side(p.border[s], `border.${s}`);
    out.border = b;
  }
  if (p.hAlign !== undefined) {
    if (!H_ALIGN.has(p.hAlign)) throw new Error(`hAlign must be one of ${[...H_ALIGN].join(', ')}`);
    out.hAlign = p.hAlign;
  }
  if (p.vAlign !== undefined) {
    if (!V_ALIGN.has(p.vAlign)) throw new Error(`vAlign must be one of ${[...V_ALIGN].join(', ')}`);
    out.vAlign = p.vAlign;
  }
  if (p.wrap !== undefined) {
    if (typeof p.wrap !== 'boolean') throw new Error('wrap must be true or false');
    out.wrap = p.wrap;
  }
  return out;
}

export function normaliseSide(b: BorderSide | null | undefined, what: string): BorderSide | null | undefined {
  return b === undefined ? undefined : side(b, what);
}

/** `later` on top of `earlier` (per property; null is kept: it means "remove"). */
export function mergePatch(earlier: StylePatch | undefined, later: StylePatch): StylePatch {
  if (!earlier) return clonePatch(later);
  const out = clonePatch(earlier);
  if (later.numberFormat !== undefined) out.numberFormat = later.numberFormat;
  if (later.font) out.font = { ...(out.font ?? {}), ...later.font };
  if (later.fill !== undefined) out.fill = later.fill;
  if (later.border) out.border = { ...(out.border ?? {}), ...later.border };
  if (later.hAlign !== undefined) out.hAlign = later.hAlign;
  if (later.vAlign !== undefined) out.vAlign = later.vAlign;
  if (later.wrap !== undefined) out.wrap = later.wrap;
  return out;
}

export function clonePatch(p: StylePatch): StylePatch {
  return JSON.parse(JSON.stringify(p)) as StylePatch;
}

/** The style the sheet views draw: the reader's style for the cell with the patch on top. */
export function applyPatchToStyle(base: CellStyle, p: StylePatch): CellStyle {
  const s: CellStyle = JSON.parse(JSON.stringify(base ?? {})) as CellStyle;
  if (p.font) {
    const f = { ...(s.font ?? {}) };
    const pf = p.font;
    if (pf.name !== undefined) f.name = pf.name;
    if (pf.size !== undefined) f.size = pf.size;
    for (const k of ['bold', 'italic', 'strike'] as const) {
      if (pf[k] === undefined) continue;
      if (pf[k]) f[k] = true;
      else delete f[k];
    }
    if (pf.underline !== undefined) {
      if (pf.underline) f.underline = 'single';
      else delete f.underline;
    }
    if (pf.color !== undefined) {
      if (pf.color === null) delete f.color;
      else f.color = pf.color;
    }
    if (Object.keys(f).length) s.font = f;
    else delete s.font;
  }
  if (p.fill !== undefined) {
    if (p.fill === null) delete s.fill;
    else s.fill = p.fill;
  }
  if (p.border) {
    const b = { ...(s.border ?? {}) };
    for (const k of SIDES) {
      const v = p.border[k];
      if (v === undefined) continue;
      if (v === null) delete b[k];
      else b[k] = { ...v };
    }
    if (Object.keys(b).length) s.border = b;
    else delete s.border;
  }
  if (p.hAlign !== undefined) {
    if (p.hAlign === 'general') delete s.hAlign;
    else s.hAlign = p.hAlign;
  }
  if (p.vAlign !== undefined) {
    if (p.vAlign === 'bottom') delete s.vAlign;
    else s.vAlign = p.vAlign;
  }
  if (p.wrap !== undefined) {
    if (p.wrap) s.wrap = true;
    else delete s.wrap;
  }
  return s;
}

export function toEnginePatch(p: StylePatch): EngineStylePatch {
  const e: EngineStylePatch = {};
  if (p.numberFormat !== undefined) e.numberFormat = p.numberFormat;
  if (p.font) {
    if (p.font.bold !== undefined) e.bold = p.font.bold;
    if (p.font.italic !== undefined) e.italic = p.font.italic;
    if (p.font.underline !== undefined) e.underline = p.font.underline;
    if (p.font.strike !== undefined) e.strike = p.font.strike;
    if (p.font.name !== undefined) e.fontName = p.font.name;
    if (p.font.size !== undefined) e.fontSize = p.font.size;
    if (p.font.color !== undefined) e.fontColor = p.font.color;
  }
  if (p.fill !== undefined) e.fill = p.fill;
  if (p.border) {
    e.border = {};
    for (const k of SIDES) {
      const v = p.border[k];
      if (v === undefined) continue;
      e.border[k] = v === null ? null : { style: ENGINE_BORDER[v.style]!, color: v.color };
    }
  }
  if (p.hAlign !== undefined) e.hAlign = p.hAlign;
  if (p.vAlign !== undefined) e.vAlign = p.vAlign;
  if (p.wrap !== undefined) e.wrap = p.wrap;
  return e;
}

/** Stable key of a patch (style interning). */
export function patchKey(p: StylePatch): string {
  const sort = (v: unknown): unknown =>
    v && typeof v === 'object' && !Array.isArray(v) ? Object.fromEntries(Object.keys(v).sort().map((k) => [k, sort((v as Record<string, unknown>)[k])])) : v;
  return JSON.stringify(sort(p));
}
