import type { CellType, CellValue } from './contract.js';
import type { EngineValue } from './engine/engine.js';
import type { RawValue } from './xlsx/reader.js';

/**
 * Match tolerance. A double carries 15-17 significant decimal digits (machine epsilon
 * 2.2e-16) and Excel writes the full double to the file. Two engines that evaluate the
 * same formula chain in a different operation order differ by a few ulps per operation;
 * 1e-12 relative allows ~4,500 ulps of accumulated rounding noise while still separating
 * $1,000,000,000.00 from $1,000,000,000.01 (relative 1e-11).
 * Near zero a relative bound is meaningless (Excel snaps cancellation results such as
 * 0.1+0.2-0.3 to 0 where IEEE gives 5.6e-17), so differences up to 1e-14 in absolute
 * terms also match: far below any displayed or financially meaningful amount.
 */
export const REL_TOL = 1e-12;
export const ABS_TOL = 1e-14;
/** The tolerance used before 2026-12-20; cells between it and REL_TOL are reported as near-matches. */
export const OLD_REL_TOL = 1e-9;
export const OLD_ABS_TOL = 1e-12;

export function numbersMatch(a: number, b: number): boolean {
  if (a === b) return true;
  const d = Math.abs(a - b);
  return d <= ABS_TOL || d <= REL_TOL * Math.max(Math.abs(a), Math.abs(b));
}

/** True when a and b do not match but would have under the old, looser tolerance. */
export function numbersNearMatch(a: number, b: number): boolean {
  if (numbersMatch(a, b)) return false;
  const d = Math.abs(a - b);
  return d <= OLD_ABS_TOL || d <= OLD_REL_TOL * Math.max(Math.abs(a), Math.abs(b));
}

/** Near-match between a cached value and the engine's value (numbers only). */
export function valuesNearMatch(cached: RawValue, computed: EngineValue): boolean {
  return cached.type === 'number' && computed.type === 'number' && numbersNearMatch(cached.value, computed.value as number);
}

/**
 * Compare the value Excel cached in the file with the engine's value.
 * Numbers within relative 1e-12 or absolute 1e-14; strings, booleans and error codes exact.
 * Dates are serial numbers and are compared as numbers (the reader converts t="d" cells to serials
 * in the workbook's own date system).
 */
export function valuesMatch(cached: RawValue, computed: EngineValue): boolean {
  switch (cached.type) {
    case 'number':
      return computed.type === 'number' && numbersMatch(cached.value, computed.value as number);
    case 'string':
      if (computed.type === 'empty') return cached.value === '';
      return computed.type === 'string' && computed.value === cached.value;
    case 'boolean':
      return computed.type === 'boolean' && computed.value === cached.value;
    case 'error':
      return computed.type === 'error' && String(computed.value).toUpperCase() === cached.value.toUpperCase();
  }
}

export function engineToCellValue(v: EngineValue): CellValue {
  return v.type === 'empty' ? null : (v.value as CellValue);
}

export function engineToCellType(v: EngineValue): CellType {
  return v.type;
}

export function rawToCellValue(v: RawValue | undefined): CellValue {
  return v ? v.value : null;
}

export function sameEngineValue(a: EngineValue | undefined, b: EngineValue | undefined): boolean {
  if (!a || !b) return a === b;
  if (a.type !== b.type) return false;
  if (a.type === 'number') return Object.is(a.value, b.value) || a.value === b.value;
  return a.value === b.value;
}

/** Display form of a stored formula: strip OOXML future-function prefixes. */
export function displayFormula(f: string): string {
  return '=' + f.replace(/_xlfn\._xlws\.|_xlfn\.|_xlws\.|_xlpm\./gi, '');
}
