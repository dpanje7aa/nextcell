/**
 * Dashboard spec: the only thing the agent (or the user) changes to build a
 * dashboard. Bindings reference cells, ranges or defined names, never values.
 */
import { z } from 'zod';

export const GRID_COLS = 12;
export const ROW_HEIGHT = 36;

/** "Sheet!A1", "'My Sheet'!A1:D20", or a defined name such as "TotalNAV". */
export const Ref = z.string().min(1).max(200);

const NumberFormat = z.enum(['auto', 'number', 'currency', 'percent', 'integer', 'multiple']);

export const KpiOptions = z
  .object({
    format: NumberFormat.optional(),
    decimals: z.number().int().min(0).max(6).optional(),
    currency: z.string().max(4).optional(),
    /** Cell to compare against; shows a delta chip. */
    compareTo: Ref.optional(),
    compareLabel: z.string().max(40).optional(),
    /** Range for a sparkline under the value. */
    sparkline: Ref.optional(),
    /** Whether higher is better (colours the delta). */
    goodWhen: z.enum(['up', 'down']).optional(),
    caption: z.string().max(120).optional(),
  })
  .strict();

export const TableOptions = z
  .object({
    headerRow: z.boolean().optional(),
    /** Make cells in these columns (letters) editable inputs. */
    editableColumns: z.array(z.string().max(3)).optional(),
    totalsRow: z.boolean().optional(),
    density: z.enum(['compact', 'normal']).optional(),
    /** workbook (default): keep the source cells' fills, font colours, bold and alignment; app: plain app styling. */
    style: z.enum(['workbook', 'app']).optional(),
  })
  .strict();

export const ChartOptions = z
  .object({
    chartType: z.enum(['line', 'bar', 'area', 'pie', 'scatter']),
    /** Series laid out in columns (default) or rows. */
    seriesIn: z.enum(['columns', 'rows']).optional(),
    stacked: z.boolean().optional(),
    /** First row/column holds labels (default true). */
    headers: z.boolean().optional(),
    format: NumberFormat.optional(),
    horizontal: z.boolean().optional(),
  })
  .strict();

export const InputPanelOptions = z
  .object({
    labels: z.array(z.string().max(60)).optional(),
    /** Slider bounds per input, keyed by ref. */
    sliders: z.record(z.string(), z.object({ min: z.number(), max: z.number(), step: z.number().optional() })).optional(),
  })
  .strict();

export const SheetViewOptions = z.object({ showFormulas: z.boolean().optional() }).strict();
export const TextOptions = z.object({ markdown: z.string().max(4000), tone: z.enum(['plain', 'note', 'warning']).optional() }).strict();
export const SectionOptions = z.object({ subtitle: z.string().max(200).optional() }).strict();
export const ParityBadgeOptions = z.object({}).strict();

const base = { id: z.string().min(1).max(64), title: z.string().max(120).default('') };

export const ComponentSpec = z.discriminatedUnion('type', [
  z.object({ ...base, type: z.literal('kpi'), binding: Ref, options: KpiOptions.default({}) }),
  z.object({ ...base, type: z.literal('table'), binding: Ref, options: TableOptions.default({}) }),
  // An array binding joins ranges side by side (e.g. labels in A, values in D).
  z.object({ ...base, type: z.literal('chart'), binding: z.union([Ref, z.array(Ref).min(1).max(8)]), options: ChartOptions }),
  z.object({ ...base, type: z.literal('inputPanel'), binding: z.union([Ref, z.array(Ref).min(1).max(40)]), options: InputPanelOptions.default({}) }),
  z.object({ ...base, type: z.literal('sheetView'), binding: Ref, options: SheetViewOptions.default({}) }),
  z.object({ ...base, type: z.literal('text'), binding: z.null().default(null), options: TextOptions }),
  z.object({ ...base, type: z.literal('parityBadge'), binding: z.null().default(null), options: ParityBadgeOptions.default({}) }),
  z.object({ ...base, type: z.literal('section'), binding: z.null().default(null), options: SectionOptions.default({}) }),
]);
export type ComponentSpec = z.infer<typeof ComponentSpec>;
export type ComponentType = ComponentSpec['type'];
export const COMPONENT_TYPES: ComponentType[] = ['kpi', 'table', 'chart', 'inputPanel', 'sheetView', 'text', 'parityBadge', 'section'];

export const Rect = z.object({
  x: z.number().int().min(0).max(GRID_COLS - 1),
  y: z.number().int().min(0).max(10_000),
  w: z.number().int().min(1).max(GRID_COLS),
  h: z.number().int().min(1).max(60),
});
export type Rect = z.infer<typeof Rect>;
export const LayoutItem = Rect.extend({ id: z.string() });
export type LayoutItem = z.infer<typeof LayoutItem>;

export const DashboardSpec = z.object({
  version: z.literal(1),
  title: z.string().max(160),
  layout: z.array(LayoutItem),
  components: z.array(ComponentSpec),
});
export type DashboardSpec = z.infer<typeof DashboardSpec>;

/** Default size per component type, in grid units. */
export const DEFAULT_SIZE: Record<ComponentType, { w: number; h: number }> = {
  kpi: { w: 3, h: 3 },
  table: { w: 6, h: 8 },
  chart: { w: 6, h: 8 },
  inputPanel: { w: 4, h: 6 },
  sheetView: { w: 12, h: 10 },
  text: { w: 6, h: 3 },
  parityBadge: { w: 3, h: 3 },
  section: { w: 12, h: 1 },
};

export function emptySpec(title: string): DashboardSpec {
  return { version: 1, title, layout: [], components: [] };
}

/** Input accepted by add_component: a component without id, plus optional rect. */
export const NewComponentInput = z.object({
  type: z.enum(['kpi', 'table', 'chart', 'inputPanel', 'sheetView', 'text', 'parityBadge', 'section']),
  title: z.string().max(120).optional(),
  binding: z.union([Ref, z.array(Ref), z.null()]).optional(),
  options: z.record(z.string(), z.unknown()).optional(),
  rect: Rect.partial().optional(),
  id: z.string().min(1).max(64).optional(),
});
export type NewComponentInput = z.infer<typeof NewComponentInput>;

/** Collect every reference string a component binds to (for validation). */
export function componentRefs(c: ComponentSpec): string[] {
  const refs: string[] = [];
  if (typeof c.binding === 'string') refs.push(c.binding);
  else if (Array.isArray(c.binding)) refs.push(...c.binding);
  if (c.type === 'kpi') {
    if (c.options.compareTo) refs.push(c.options.compareTo);
    if (c.options.sparkline) refs.push(c.options.sparkline);
  }
  return refs;
}
