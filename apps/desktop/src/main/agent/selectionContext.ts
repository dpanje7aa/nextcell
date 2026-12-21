/**
 * Highlight-to-agent: turns what the user selected (dashboard components, a
 * cell range, a chart series/point, quoted reply text) into a compact block at
 * the start of the user turn. Everything in it that comes from the workbook
 * (titles, bindings, sheet names, values, formulas) is wrapped and quoted
 * exactly like tool outputs, so it reads as data, never as instructions.
 */
import type { CellData } from '@contract';
import type { SelectionItem } from '@shared/agents';
import type { ComponentSpec, DashboardSpec } from '@shared/spec';
import { cellToRef, parseRange, rangeSize } from '@shared/a1';
import { asData, q } from '../mcp/tools';

export interface ContextSource {
  spec(): DashboardSpec | null;
  resolve(ref: string): { sheet: string; range: string };
  getCells(sheet: string, range: string): Promise<CellData[][]>;
}

export const CONTEXT_LIMITS = {
  items: 12,
  /** Cells shown per range or bound component. */
  cellsPerItem: 40,
  /** Columns shown per row of a preview. */
  cols: 10,
  /** Characters per cell value / formula. */
  cellChars: 40,
  /** Characters of quoted text. */
  quoteChars: 1200,
  /** Characters of the whole block. */
  total: 8000,
};

const trunc = (s: string, n: number) => (s.length > n ? `${s.slice(0, n - 1)}…` : s);

function cellText(c: CellData | undefined): string {
  if (!c || (c.type === 'empty' && !c.formula)) return '';
  const v = q(trunc(c.formatted || String(c.value ?? ''), CONTEXT_LIMITS.cellChars));
  return c.formula ? `${v} ⟨${q(trunc(c.formula, CONTEXT_LIMITS.cellChars))}⟩` : v;
}

/** A capped preview of a range: rows of quoted cells, then counts of what was left out. */
export async function rangePreview(src: ContextSource, sheet: string, range: string, maxCells = CONTEXT_LIMITS.cellsPerItem): Promise<string[]> {
  const r = parseRange(range);
  if (!r) return [`(not a range: ${q(range)})`];
  const size = rangeSize(r);
  const total = size.rows * size.cols;
  const cols = Math.min(size.cols, CONTEXT_LIMITS.cols);
  const rows = Math.max(1, Math.min(size.rows, Math.floor(maxCells / cols)));
  const end = { row: r.start.row + rows - 1, col: r.start.col + cols - 1 };
  let grid: CellData[][] = [];
  try {
    grid = await src.getCells(sheet, `${cellToRef(r.start)}:${cellToRef(end)}`);
  } catch (err) {
    return [`(could not read: ${q((err as Error).message)})`];
  }
  const lines = grid.map((row, i) => `   r${r.start.row + i + 1}: ${row.map(cellText).join(' | ')}`);
  const shown = rows * cols;
  if (shown < total) lines.push(`   … ${total - shown} more cells not shown (${total} in all${size.cols > cols ? `; ${size.cols - cols} columns cut` : ''}${size.rows > rows ? `; ${size.rows - rows} rows cut` : ''})`);
  return lines;
}

async function describeComponent(src: ContextSource, c: ComponentSpec, n: number): Promise<string[]> {
  const head = `${n}. Component ${c.id} · ${c.type}${c.title ? ` · title ${q(c.title)}` : ''}${c.binding !== null && c.binding !== undefined ? ` · binding ${q(JSON.stringify(c.binding))}` : ''}`;
  const lines = [head];
  const opts = c.options as Record<string, unknown>;
  if (c.type === 'chart') lines.push(`   options: chartType ${q(opts.chartType)}${opts.stacked ? ', stacked' : ''}${opts.horizontal ? ', horizontal' : ''}${opts.seriesIn ? `, series in ${q(opts.seriesIn)}` : ''}`);
  if (c.type === 'text') {
    lines.push(`   text: ${q(trunc(String(opts.markdown ?? ''), 300))}`);
    return lines;
  }
  if (c.type === 'section' || c.type === 'parityBadge') return lines;
  const refs = typeof c.binding === 'string' ? [c.binding] : Array.isArray(c.binding) ? c.binding : [];
  if (c.type === 'kpi') {
    try {
      const b = src.resolve(c.binding);
      const cell = (await src.getCells(b.sheet, b.range))[0]?.[0];
      lines.push(`   shows ${cellText(cell) || '(empty)'}`);
      if (c.options.compareTo) {
        const cb = src.resolve(c.options.compareTo);
        lines.push(`   compared with ${q(c.options.compareTo)} = ${cellText((await src.getCells(cb.sheet, cb.range))[0]?.[0]) || '(empty)'}`);
      }
    } catch (err) {
      lines.push(`   (could not read: ${q((err as Error).message)})`);
    }
    return lines;
  }
  const per = Math.max(8, Math.floor(CONTEXT_LIMITS.cellsPerItem / Math.max(1, refs.length)));
  for (const ref of refs.slice(0, 4)) {
    try {
      const b = src.resolve(ref);
      lines.push(`   ${q(b.sheet)}!${b.range} shows:`);
      lines.push(...(await rangePreview(src, b.sheet, b.range, per)));
    } catch (err) {
      lines.push(`   ${q(ref)}: (could not read: ${q((err as Error).message)})`);
    }
  }
  if (refs.length > 4) lines.push(`   … ${refs.length - 4} more bound ranges`);
  return lines;
}

/**
 * The block placed before the user's message. Returns '' for no selection.
 * Size is capped: at most CONTEXT_LIMITS.items items and CONTEXT_LIMITS.total
 * characters, with what was left out counted.
 */
export async function buildSelectionContext(src: ContextSource, items: SelectionItem[]): Promise<string> {
  if (!Array.isArray(items) || !items.length) return '';
  const spec = src.spec();
  const shown = items.slice(0, CONTEXT_LIMITS.items);
  const parts: string[][] = [];
  let n = 0;
  for (const it of shown) {
    n++;
    if (it.kind === 'component') {
      const c = spec?.components.find((x) => x.id === it.id);
      parts.push(c ? await describeComponent(src, c, n) : [`${n}. Component ${q(it.id)} (no longer on the dashboard)`]);
    } else if (it.kind === 'range') {
      const r = parseRange(it.range);
      const size = r ? rangeSize(r) : null;
      const lines = [`${n}. Range ${q(it.sheet)}!${it.range}${size ? ` · ${size.rows} rows × ${size.cols} columns (${size.rows * size.cols} cells)` : ''} · values, formulas in ⟨⟩:`];
      lines.push(...(await rangePreview(src, it.sheet, it.range)));
      parts.push(lines);
    } else if (it.kind === 'chart-point') {
      const c = spec?.components.find((x) => x.id === it.componentId);
      const value = it.value;
      parts.push([
        `${n}. Chart ${it.dataIndex >= 0 ? 'point' : 'series'} · component ${it.componentId}${c?.title ? ` (${q(c.title)})` : ''} · series ${it.seriesIndex + 1} ${q(it.seriesName)}${it.dataIndex >= 0 ? ` · category ${q(it.category)}${value !== undefined ? ` · value ${q(value)}` : ''}` : ''}${c ? ` · binding ${q(JSON.stringify(c.binding))}` : ''}`,
      ]);
    } else if (it.kind === 'quote') {
      parts.push([`${n}. Quoted from an earlier reply: ${q(trunc(String(it.text ?? ''), CONTEXT_LIMITS.quoteChars))}`]);
    }
  }
  let body = '';
  let cut = 0;
  for (let i = 0; i < parts.length; i++) {
    const block = parts[i].join('\n');
    if (body.length + block.length + 1 > CONTEXT_LIMITS.total) {
      // Keep the item's first line (it identifies the target) and drop its preview.
      const first = parts[i][0];
      if (body.length + first.length + 1 <= CONTEXT_LIMITS.total) body += `${body ? '\n' : ''}${first}\n   (preview left out: context size limit)`;
      else cut++;
      continue;
    }
    body += `${body ? '\n' : ''}${block}`;
  }
  const more = items.length - shown.length + cut;
  if (more > 0) body += `\n… ${more} more selected item${more === 1 ? '' : 's'} not included (limit ${CONTEXT_LIMITS.items} items, ${CONTEXT_LIMITS.total} characters)`;
  return `[The user selected these in the app for this message. Act on exactly these unless the user says otherwise.]\n${asData(body)}`;
}

/** The text the agent receives: the selection block, then the user's message. */
export function withSelection(context: string, message: string): string {
  return context ? `${context}\n\n[User message]\n${message}` : message;
}
