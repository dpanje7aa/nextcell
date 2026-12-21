/**
 * Large SYNTHETIC workbooks for scalability tests. Every cached value is computed
 * here with plain JavaScript arithmetic (no spreadsheet engine). All numbers are
 * multiples of 0.25 well below 2^53, so the sums are exact in binary floating point.
 */
import type { SynthCell, SynthWorkbook } from './xlsx-builder.js';

/**
 * Ledger!A = amount, B = A*2, C = running total of B (=SUM(B$1:Bn), ranges over
 * formula cells), D = running total of A (=SUM(A$1:An), ranges over constants).
 * Summary reads the running-total columns as whole columns.
 */
export function runningTotalWorkbook(n: number): SynthWorkbook & { expect: Record<string, number> } {
  const amount = (r: number) => ((r * 37) % 101) - 50 + 0.25 * (r % 4);
  const ledger: SynthCell[] = [];
  let runA = 0, runB = 0, sumC = 0, maxD = -Infinity;
  for (let r = 1; r <= n; r++) {
    const a = amount(r);
    runA += a;
    runB += 2 * a;
    sumC += runB;
    maxD = Math.max(maxD, runA);
    ledger.push({ ref: `A${r}`, v: a });
    ledger.push({ ref: `B${r}`, f: `A${r}*2`, v: 2 * a });
    ledger.push({ ref: `C${r}`, f: `SUM(B$1:B${r})`, v: runB });
    ledger.push({ ref: `D${r}`, f: `SUM(A$1:A${r})`, v: runA });
  }
  const summary: SynthCell[] = [
    { ref: 'A1', f: 'SUM(Ledger!C:C)', v: sumC },
    { ref: 'A2', f: 'MAX(Ledger!D:D)', v: maxD },
    { ref: 'A3', f: `Ledger!D${n}-Ledger!C${n}/2`, v: runA - runB / 2 },
  ];
  return {
    sheets: [{ name: 'Ledger', cells: ledger }, { name: 'Summary', cells: summary }],
    expect: { sumC, maxD, lastC: runB, lastD: runA },
  };
}

export const CATEGORIES = 40;

/**
 * Data: A = id, B = category text, C = amount, D = C*1.5 (formula), E1 = SUM(D:D).
 * Summary: per category SUMIFS/COUNTIFS over whole columns, and VLOOKUPs over Data!A:D
 * (some ids are missing, giving #N/A, caught by IFERROR in the next column).
 * Note: the engine spends ~50 ms per exact VLOOKUP over 50,000 rows on every full
 * recalculation, so the lookup count dominates load and edit time.
 */
export function wholeColumnWorkbook(n: number, lookups = 100): SynthWorkbook {
  const data: SynthCell[] = [];
  const sums = new Array<number>(CATEGORIES).fill(0);
  const counts = new Array<number>(CATEGORIES).fill(0);
  const dById = new Map<number, number>();
  let total = 0;
  for (let r = 1; r <= n; r++) {
    const id = 1000 + r;
    const cat = r % CATEGORIES;
    const c = (r % 200) + 0.5;
    const d = c * 1.5;
    sums[cat]! += d;
    counts[cat]!++;
    total += d;
    dById.set(id, d);
    data.push({ ref: `A${r}`, v: id }, { ref: `B${r}`, v: `CAT${cat}` }, { ref: `C${r}`, v: c }, { ref: `D${r}`, f: `C${r}*1.5`, v: d });
  }
  data.push({ ref: 'E1', f: 'SUM(D:D)', v: total });
  const summary: SynthCell[] = [];
  for (let k = 0; k < CATEGORIES; k++) {
    const row = k + 1;
    summary.push(
      { ref: `A${row}`, v: `CAT${k}` },
      { ref: `B${row}`, f: `SUMIFS(Data!D:D,Data!B:B,A${row})`, v: sums[k]! },
      { ref: `C${row}`, f: `COUNTIFS(Data!B:B,A${row})`, v: counts[k]! },
    );
  }
  let lookupSum = 0;
  for (let k = 0; k < lookups; k++) {
    const row = k + 1;
    // every 10th id is beyond the data, so VLOOKUP returns #N/A there
    const id = k % 10 === 9 ? 1000 + n + 1 + k : 1000 + 1 + ((k * 97) % n);
    const d = dById.get(id);
    lookupSum += d ?? 0;
    summary.push(
      { ref: `E${row}`, v: id },
      { ref: `F${row}`, f: `VLOOKUP(E${row},Data!A:D,4,FALSE)`, v: d ?? { error: '#N/A' } },
      { ref: `G${row}`, f: `IFERROR(F${row},0)`, v: d ?? 0 },
    );
  }
  summary.push({ ref: 'H1', f: 'SUM(G:G)', v: lookupSum });
  summary.push({ ref: 'H2', f: 'SUM(B:B)-Data!E1', v: 0 });
  return { sheets: [{ name: 'Data', cells: data }, { name: 'Summary', cells: summary }] };
}
