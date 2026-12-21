/**
 * Cell display text with an Excel-compatible number formatter (numfmt, MIT licence).
 *
 * IronCalc's own formatter differs from Excel on common financial formats (0.125 with
 * "0%" gives 12%, 1.005 with "0.00" gives 1.00, fractions render as "  /1"), so the
 * displayed text is produced here from the cell's value and number-format code.
 * Where a format cannot be rendered the way Excel renders it, the value is shown in
 * General format and `fallback` is set, never a wrong or garbage string.
 */
import { format as nfFormat, formatColor as nfColor, getFormatDateInfo, isDateFormat, tokenize } from 'numfmt';
import type { EngineValue } from './engine/engine.js';

/** Days between the 1900 and 1904 date systems (serial 0 in 1904 = serial 1462 in 1900). */
const DAYS_1904 = 1462;
/** Largest serial Excel can show as a date (9999-12-31 is 2958465). */
const MAX_DATE_SERIAL = 2958466;

const OPTIONS = { locale: 'en-US', throws: true, dateErrorThrows: true, leap1900: true, nbsp: false } as const;

export interface Formatted {
  text: string;
  fallback: boolean;
  /** "#RRGGBB" from a colour section of the format ("[Red]"), when it applies to this value. */
  color?: string;
}

/** Excel's eight named format colours. */
const NAMED_COLORS: Record<string, string> = {
  black: '#000000', blue: '#0000FF', cyan: '#00FFFF', green: '#00FF00', magenta: '#FF00FF', red: '#FF0000', white: '#FFFFFF', yellow: '#FFFF00',
};

function colorOf(code: string, x: number | string): string | undefined {
  if (!code.includes('[')) return undefined;
  try {
    const c = nfColor(code, x, { throws: false });
    if (typeof c !== 'string') return undefined;
    const named = NAMED_COLORS[c.toLowerCase()];
    if (named) return named;
    return /^#[0-9a-f]{6}$/i.test(c) ? c.toUpperCase() : undefined;
  } catch {
    return undefined;
  }
}

interface FormatPlan {
  /** null: cannot be rendered faithfully */
  ok: boolean;
  isDate: boolean;
  /** format uses calendar parts (year, month, day): shift 1904 serials */
  usesCalendar: boolean;
}

const planCache = new Map<string, FormatPlan>();

function plan(code: string): FormatPlan {
  let p = planCache.get(code);
  if (p) return p;
  try {
    const toks = tokenize(code);
    // DBNum/NatNum (East Asian numerals) and non-Gregorian calendars are not rendered by numfmt.
    const unsupported = toks.some((t) => t.type === 'DBNUM' || t.type === 'NATNUM' || t.type === 'CALENDAR' || t.type === 'ERROR');
    // Validate by formatting once (throws on an invalid pattern).
    nfFormat(code, 1, OPTIONS);
    const isDate = isDateFormat(code);
    const di = isDate ? getFormatDateInfo(code) : null;
    const usesCalendar = !!di && (di.year || di.month || di.day || /d|e/i.test(toks.filter((t) => t.type === 'DATETIME').map((t) => String(t.value)).join('')));
    p = { ok: !unsupported, isDate, usesCalendar };
  } catch {
    p = { ok: false, isDate: false, usesCalendar: false };
  }
  if (planCache.size > 5000) planCache.clear();
  planCache.set(code, p);
  return p;
}

/** Excel's General rendering (standard column width), used for fallbacks. */
export function formatGeneral(v: number): string {
  try {
    return nfFormat('General', v, OPTIONS);
  } catch {
    return String(v);
  }
}

/**
 * Render a cell value with its number-format code the way Excel displays it.
 * `code` null means the engine did not report a format (treated as General).
 */
export function formatValue(v: EngineValue, code: string | null, date1904: boolean): Formatted {
  switch (v.type) {
    case 'empty': return { text: '', fallback: false };
    case 'error': return { text: String(v.value), fallback: false };
    case 'boolean': return { text: v.value ? 'TRUE' : 'FALSE', fallback: false };
    default: break;
  }
  const fmt = code === null || code === '' ? 'General' : code;
  const p = plan(fmt);
  if (v.type === 'string') {
    const s = String(v.value);
    if (!p.ok) return { text: s, fallback: fmt.includes('@') };
    try {
      const color = colorOf(fmt, s);
      return { text: nfFormat(fmt, s, OPTIONS), fallback: false, ...(color ? { color } : {}) };
    } catch {
      return { text: s, fallback: true };
    }
  }
  const n = v.value as number;
  if (!Number.isFinite(n)) return { text: String(n), fallback: true };
  if (!p.ok) return { text: formatGeneral(n), fallback: true };
  let x = n;
  if (p.isDate) {
    // Excel shows ##### for negative or out-of-range dates and times: never print a made-up date.
    if (date1904 && p.usesCalendar) x = n + DAYS_1904;
    if (n < 0 || x >= MAX_DATE_SERIAL) return { text: formatGeneral(n), fallback: true };
  }
  try {
    const color = colorOf(fmt, x);
    return { text: nfFormat(fmt, x, OPTIONS), fallback: false, ...(color ? { color } : {}) };
  } catch {
    return { text: formatGeneral(n), fallback: true };
  }
}

/** Number-format codes with quoted text, escapes and colour/condition brackets removed. */
function codeSkeleton(code: string): string {
  return code.replace(/"[^"]*"/g, '').replace(/\\./g, '').replace(/\[(?!\$)[^\]]*\]/g, '');
}

type FormatCategory = 'percent' | 'currency' | 'date' | 'scientific' | 'other';

function categoryOf(code: string): FormatCategory {
  const sk = codeSkeleton(code);
  if (sk.includes('%')) return 'percent';
  if (/E[+-]/i.test(sk)) return 'scientific';
  try {
    if (isDateFormat(code)) return 'date';
  } catch {
    /* not a date */
  }
  if (/[$€£¥]|\[\$[^\]]+\]/.test(code.replace(/"[^"]*"/g, ''))) return 'currency';
  return 'other';
}

/**
 * Whether two number formats show the same kind of number (both percentages, both currency,
 * both dates, both scientific). Typing "1%" into a cell formatted "0.00%" makes the engine pick
 * "0%"; Excel keeps the cell's own percentage format, so the caller restores it.
 */
export function sameFormatCategory(a: string | null, b: string | null): boolean {
  if (!a || !b || a === 'General' || b === 'General') return false;
  const ca = categoryOf(a);
  return ca !== 'other' && ca === categoryOf(b);
}
