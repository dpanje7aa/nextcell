import type { CellData } from '@shared/ipc';

export type NumFormat = 'auto' | 'number' | 'currency' | 'percent' | 'integer' | 'multiple';

/** Guess a display format from the core's formatted string. */
export function inferFormat(c: CellData): NumFormat {
  // Accounting formats pad with spaces and put the sign/parens around the symbol: " $ 1,234.50 ", "($ 12)".
  const f = (c.formatted ?? '').trim();
  if (f.endsWith('%')) return 'percent';
  if (/^[-(]?\s*[$€£¥]/.test(f)) return 'currency';
  if (/x$/i.test(f)) return 'multiple';
  return 'number';
}

export function formatNumber(v: number, fmt: NumFormat, decimals?: number, currency = '$'): string {
  const abs = Math.abs(v);
  const sign = v < 0 ? '-' : '';
  switch (fmt) {
    case 'percent':
      return `${(v * 100).toFixed(decimals ?? 2)}%`;
    case 'integer':
      return Math.round(v).toLocaleString('en-US');
    case 'multiple':
      return `${v.toFixed(decimals ?? 2)}x`;
    case 'currency': {
      if (decimals === undefined && abs >= 1e6) return `${sign}${currency}${compact(abs)}`;
      return `${sign}${currency}${abs.toLocaleString('en-US', { minimumFractionDigits: decimals ?? 0, maximumFractionDigits: decimals ?? 0 })}`;
    }
    default:
      if (decimals === undefined && abs >= 1e6) return `${sign}${compact(abs)}`;
      return v.toLocaleString('en-US', { minimumFractionDigits: decimals ?? 0, maximumFractionDigits: decimals ?? (abs < 10 ? 2 : 0) });
  }
}

function compact(abs: number): string {
  if (abs >= 1e9) return `${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${(abs / 1e6).toFixed(2)}M`;
  return abs.toLocaleString('en-US');
}

/** KPI display: explicit format wins; otherwise the core's formatted text. */
export function displayCell(c: CellData | undefined, fmt?: NumFormat, decimals?: number, currency?: string): string {
  if (!c) return '—';
  if (c.type === 'error') return String(c.value);
  if (c.type === 'number' && typeof c.value === 'number') {
    if (fmt && fmt !== 'auto') return formatNumber(c.value, fmt, decimals, currency);
    const f = c.formatted?.trim();
    if (f) {
      // Compact very large currency/number values for tiles.
      if (Math.abs(c.value) >= 1e6 && decimals === undefined) return formatNumber(c.value, inferFormat(c), undefined, /^[-(]?\s*([$€£¥])/.exec(f)?.[1] ?? '');
      return f;
    }
    return formatNumber(c.value, 'number', decimals);
  }
  return c.formatted?.trim() || String(c.value ?? '');
}
