/** Pure dashboard-spec operations: add/update/remove/move, auto-placement. */
import {
  ComponentSpec,
  DEFAULT_SIZE,
  GRID_COLS,
  type DashboardSpec,
  type LayoutItem,
  type NewComponentInput,
  type Rect,
} from '@shared/spec';

export function clone<T>(v: T): T {
  return structuredClone(v);
}

function overlaps(a: Rect, b: Rect): boolean {
  return a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;
}

/** First free slot scanning top-down, left-to-right. */
export function findSlot(layout: Rect[], w: number, h: number): { x: number; y: number } {
  w = Math.min(w, GRID_COLS);
  for (let y = 0; y < 10_000; y++)
    for (let x = 0; x + w <= GRID_COLS; x++) {
      const r = { x, y, w, h };
      if (!layout.some((l) => overlaps(l, r))) return { x, y };
    }
  return { x: 0, y: layout.reduce((m, l) => Math.max(m, l.y + l.h), 0) };
}

export function nextId(spec: DashboardSpec, type: string): string {
  let n = 1;
  const ids = new Set(spec.components.map((c) => c.id));
  while (ids.has(`${type}-${n}`)) n++;
  return `${type}-${n}`;
}

/** Validate + normalise a new component. Throws a readable Error on bad input. */
export function buildComponent(spec: DashboardSpec, input: NewComponentInput): { component: ComponentSpec; rect: LayoutItem } {
  const id = input.id ?? nextId(spec, input.type);
  if (spec.components.some((c) => c.id === id)) throw new Error(`Component id "${id}" already exists`);
  const parsed = ComponentSpec.safeParse({
    id,
    type: input.type,
    title: input.title ?? '',
    binding: input.binding === undefined ? (['text', 'parityBadge', 'section'].includes(input.type) ? null : undefined) : input.binding,
    options: input.options ?? (input.type === 'chart' ? { chartType: 'line' } : {}),
  });
  if (!parsed.success) throw new Error(formatZodError(parsed.error));
  const size = DEFAULT_SIZE[input.type];
  const w = Math.min(input.rect?.w ?? size.w, GRID_COLS);
  const h = input.rect?.h ?? size.h;
  let x = input.rect?.x;
  let y = input.rect?.y;
  if (x === undefined || y === undefined) {
    const slot = findSlot(spec.layout, w, h);
    x ??= slot.x;
    y ??= slot.y;
  }
  x = Math.max(0, Math.min(x, GRID_COLS - w));
  return { component: parsed.data, rect: { id, x, y, w, h } };
}

export function formatZodError(err: { issues: { path: PropertyKey[]; message: string }[] }): string {
  return err.issues
    .slice(0, 5)
    .map((i) => `${i.path.map(String).join('.') || '(root)'}: ${i.message}`)
    .join('; ');
}

export function applyAdd(spec: DashboardSpec, component: ComponentSpec, rect: LayoutItem): DashboardSpec {
  const next = clone(spec);
  next.components.push(component);
  next.layout.push(rect);
  return next;
}

export function applyUpdate(spec: DashboardSpec, id: string, patch: Record<string, unknown>): { next: DashboardSpec; component: ComponentSpec } {
  const idx = spec.components.findIndex((c) => c.id === id);
  if (idx < 0) throw new Error(`No component "${id}". Existing: ${spec.components.map((c) => c.id).join(', ') || 'none'}`);
  const cur = spec.components[idx];
  const { options, rect, ...rest } = patch as { options?: Record<string, unknown>; rect?: Partial<Rect> } & Record<string, unknown>;
  if ('id' in rest || 'type' in rest) throw new Error('id and type cannot be changed; remove and re-add instead');
  const merged = { ...cur, ...rest, options: options ? { ...(cur.options as object), ...options } : cur.options };
  const parsed = ComponentSpec.safeParse(merged);
  if (!parsed.success) throw new Error(formatZodError(parsed.error));
  const next = clone(spec);
  next.components[idx] = parsed.data;
  if (rect) {
    const li = next.layout.findIndex((l) => l.id === id);
    if (li >= 0) next.layout[li] = clampRect({ ...next.layout[li], ...rect });
  }
  return { next, component: parsed.data };
}

export function clampRect(r: LayoutItem): LayoutItem {
  const w = Math.max(1, Math.min(GRID_COLS, Math.round(r.w)));
  return { id: r.id, w, h: Math.max(1, Math.min(60, Math.round(r.h))), x: Math.max(0, Math.min(GRID_COLS - w, Math.round(r.x))), y: Math.max(0, Math.round(r.y)) };
}

export function applyRemove(spec: DashboardSpec, id: string): DashboardSpec {
  if (!spec.components.some((c) => c.id === id)) throw new Error(`No component "${id}"`);
  const next = clone(spec);
  next.components = next.components.filter((c) => c.id !== id);
  next.layout = next.layout.filter((l) => l.id !== id);
  return next;
}

export function applyMove(spec: DashboardSpec, id: string, rect: Partial<Rect>): DashboardSpec {
  const li = spec.layout.findIndex((l) => l.id === id);
  if (li < 0) throw new Error(`No component "${id}"`);
  const next = clone(spec);
  next.layout[li] = clampRect({ ...next.layout[li], ...rect });
  return next;
}

export function applyLayout(spec: DashboardSpec, layout: LayoutItem[]): DashboardSpec {
  const next = clone(spec);
  const byId = new Map(layout.map((l) => [l.id, l]));
  next.layout = next.layout.map((l) => (byId.has(l.id) ? clampRect({ ...byId.get(l.id)!, id: l.id }) : l));
  return next;
}

export function layoutEqual(a: LayoutItem[], b: LayoutItem[]): boolean {
  if (a.length !== b.length) return false;
  const m = new Map(a.map((l) => [l.id, l]));
  return b.every((l) => {
    const o = m.get(l.id);
    return o && o.x === l.x && o.y === l.y && o.w === l.w && o.h === l.h;
  });
}
