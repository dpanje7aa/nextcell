import type { CellData } from '@shared/ipc';
import { inferFormat, type NumFormat } from './format';

/** Integers rising by a constant step (1,2,3 or 2024,2025): periods, not values. */
function isPeriodRun(cells: (CellData | undefined)[]): boolean {
  const nums = cells.filter((c) => c?.type === 'number').map((c) => c!.value as number);
  if (nums.length < 2 || nums.some((n) => !Number.isInteger(n))) return false;
  const step = nums[1] - nums[0];
  return step > 0 && nums.every((n, i) => i === 0 || n - nums[i - 1] === step);
}

/**
 * Decide whether the first column holds category labels. Real models mix
 * types there (periods 1..10 then "Terminal year"), so any text, a blank
 * header over labelled series, or a run of period numbers counts.
 */
export function firstColumnIsLabels(head: CellData[] | null, body: CellData[][]): boolean {
  if (!body.length || (body[0]?.length ?? 0) < 2) return false;
  const col = body.map((r) => r[0]);
  if (col.every((c) => c?.type !== 'number')) return true;
  if (col.some((c) => c?.type === 'string')) return true;
  if (head && !head[0]?.formatted?.trim() && head.slice(1).some((h) => h?.formatted?.trim())) return true;
  return isPeriodRun(col);
}

export function chartData(cells: CellData[][], seriesIn: 'columns' | 'rows', headers: boolean) {
  const grid = seriesIn === 'rows' ? cells[0].map((_, j) => cells.map((row) => row[j])) : cells;
  const head = headers ? grid[0] : null;
  const body = headers ? grid.slice(1) : grid;
  const labelCol = firstColumnIsLabels(head, body);
  const categories = body.map((r, i) => (labelCol ? (r[0]?.formatted?.trim() ?? '') : String(i + 1)));
  const startCol = labelCol ? 1 : 0;
  const series: { name: string; values: (number | null)[]; fmt: NumFormat }[] = [];
  for (let j = startCol; j < (grid[0]?.length ?? 0); j++) {
    const sample = body.find((r) => r[j]?.type === 'number')?.[j];
    series.push({
      name: head?.[j]?.formatted?.trim() || `Series ${j - startCol + 1}`,
      values: body.map((r) => (typeof r[j]?.value === 'number' ? (r[j].value as number) : null)),
      fmt: sample ? inferFormat(sample) : 'number',
    });
  }
  return { categories, series: series.filter((s) => s.values.some((v) => v !== null)) };
}
