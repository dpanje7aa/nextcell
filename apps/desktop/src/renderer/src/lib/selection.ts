/**
 * Highlight-to-agent, renderer side (pure functions, unit-tested): what is
 * selected on the dashboard / in a sheet / in a chart, the context chips that
 * go with the next message, and finding component ids and cell addresses in
 * the agent's replies so they can be made clickable.
 */
import type { SelectionItem } from '@shared/agents';
import type { ComponentSpec } from '@shared/spec';

export interface Picks {
  /** Selected dashboard components, in click order. */
  components: string[];
  /** A dragged cell range in a sheet view. */
  range: { sheet: string; range: string } | null;
  /** A clicked chart series or data point. */
  chart: Extract<SelectionItem, { kind: 'chart-point' }> | null;
}

export const NO_PICKS: Picks = { components: [], range: null, chart: null };

/** Click: select only this one. Shift/Cmd-click: add or remove it. */
export function pickComponent(p: Picks, id: string, additive: boolean): Picks {
  if (!additive) return { ...NO_PICKS, components: [id] };
  const has = p.components.includes(id);
  return { ...p, components: has ? p.components.filter((x) => x !== id) : [...p.components, id] };
}

export function pickComponents(p: Picks, ids: string[], additive: boolean): Picks {
  const base = additive ? p.components : [];
  return { ...(additive ? p : NO_PICKS), components: [...base, ...ids.filter((i) => !base.includes(i))] };
}

export function hasPicks(p: Picks): boolean {
  return p.components.length > 0 || p.range !== null || p.chart !== null;
}

const TYPE_NAMES: Record<string, string> = { kpi: 'KPI', table: 'table', chart: 'chart', inputPanel: 'inputs', sheetView: 'sheet', text: 'note', parityBadge: 'parity badge', section: 'section' };

/** A chip label for a component: its title, or its type and id. */
export function componentLabel(c: ComponentSpec | undefined, id: string): string {
  if (!c) return id;
  const t = (c.title ?? '').trim();
  if (t) return t.length > 40 ? `${t.slice(0, 39)}…` : t;
  return `${TYPE_NAMES[c.type] ?? c.type} ${id}`;
}

/** "Input sheet!B11:C20" with quotes only where Excel needs them. */
export function rangeLabel(sheet: string, range: string): string {
  return `${/^[A-Za-z_][\w.]*$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`}!${range}`;
}

/** The chips for the current picks (one per component, range or chart point). */
export function picksToItems(p: Picks, components: ComponentSpec[]): SelectionItem[] {
  const out: SelectionItem[] = [];
  // A picked chart point already names its chart.
  for (const id of p.components) if (p.chart?.componentId !== id) out.push({ kind: 'component', id, label: componentLabel(components.find((c) => c.id === id), id) });
  if (p.range) out.push({ kind: 'range', sheet: p.range.sheet, range: p.range.range, label: rangeLabel(p.range.sheet, p.range.range) });
  if (p.chart) out.push(p.chart);
  return out;
}

export function itemKey(i: SelectionItem): string {
  switch (i.kind) {
    case 'component':
      return `c:${i.id}`;
    case 'range':
      return `r:${i.sheet}!${i.range}`;
    case 'chart-point':
      return `p:${i.componentId}:${i.seriesIndex}:${i.dataIndex}`;
    case 'quote':
      return `q:${i.text.slice(0, 200)}`;
  }
}

/** Add chips, skipping ones already there; at most `max` chips. */
export function addChips(chips: SelectionItem[], add: SelectionItem[], max = 12): SelectionItem[] {
  const seen = new Set(chips.map(itemKey));
  const out = [...chips];
  for (const a of add) {
    if (seen.has(itemKey(a)) || out.length >= max) continue;
    seen.add(itemKey(a));
    out.push(a);
  }
  return out;
}

export function quoteItem(text: string): SelectionItem {
  const t = text.trim().replace(/\s+/g, ' ');
  return { kind: 'quote', text: t.slice(0, 4000), label: `“${t.length > 28 ? `${t.slice(0, 27)}…` : t}”` };
}

/** Rectangle intersection (marquee selection). */
export function intersects(a: { left: number; top: number; right: number; bottom: number }, b: { left: number; top: number; right: number; bottom: number }): boolean {
  return a.left < b.right && a.right > b.left && a.top < b.bottom && a.bottom > b.top;
}

// ---------- references in agent replies ----------

export type RefPart = { text: string } | { text: string; component: string } | { text: string; sheet: string; range: string };

/**
 * Split text into plain parts and references: component ids that exist on the
 * dashboard, and cell/range addresses on known sheets ("Inputs!B3",
 * "'Input sheet'!B11:C20", "Inputs!$B$3"). Only exact, known targets link.
 */
export function splitRefs(text: string, componentIds: string[], sheets: string[]): RefPart[] {
  if (!text) return [];
  const ids = [...componentIds].filter(Boolean).sort((a, b) => b.length - a.length);
  const esc = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const sheetAlts = [...sheets].sort((a, b) => b.length - a.length).map((s) => `'${esc(s.replace(/'/g, "''"))}'|${/^[A-Za-z_][\w.]*$/.test(s) ? esc(s) : `(?!)`}`);
  const parts: string[] = [];
  if (sheetAlts.length) parts.push(`(?<sheet>${sheetAlts.join('|')})!(?<range>\\$?[A-Z]{1,3}\\$?\\d{1,7}(?::\\$?[A-Z]{1,3}\\$?\\d{1,7})?)`);
  if (ids.length) parts.push(`(?<![\\w-])(?<id>${ids.map(esc).join('|')})(?![\\w-])`);
  if (!parts.length) return [{ text }];
  const re = new RegExp(parts.join('|'), 'g');
  const out: RefPart[] = [];
  let last = 0;
  for (const m of text.matchAll(re)) {
    const at = m.index ?? 0;
    if (at > last) out.push({ text: text.slice(last, at) });
    const g = m.groups ?? {};
    if (g.id) out.push({ text: m[0], component: g.id });
    else if (g.sheet && g.range) {
      const raw = g.sheet.startsWith("'") ? g.sheet.slice(1, -1).replace(/''/g, "'") : g.sheet;
      const sheet = sheets.find((s) => s.toLowerCase() === raw.toLowerCase()) ?? raw;
      out.push({ text: m[0], sheet, range: g.range.replace(/\$/g, '') });
    } else out.push({ text: m[0] });
    last = at + m[0].length;
  }
  if (last < text.length) out.push({ text: text.slice(last) });
  return out;
}

/** Components a tool call changed (for a brief highlight on the dashboard). */
export function changedComponent(name: string | undefined, input: unknown, summary?: string): string | null {
  const i = (input ?? {}) as { id?: unknown };
  if ((name === 'update_component' || name === 'move_component') && typeof i.id === 'string') return i.id;
  if (name === 'add_component' && summary) {
    const m = /Added ([\w-]+) \(/.exec(summary);
    if (m) return m[1];
  }
  return null;
}
