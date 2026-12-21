/** The open workbook's style table, fetched once per workbook and shared by every grid. */
import type { CellStyle, WorkbookStyles } from '@shared/ipc';

let cached: { id: string; p: Promise<WorkbookStyles | null> } | null = null;

export function styleTable(workbookId: string, fetch: () => Promise<WorkbookStyles | null> = () => window.api.workbookStyles()): Promise<WorkbookStyles | null> {
  if (cached?.id !== workbookId) cached = { id: workbookId, p: fetch().catch(() => null) };
  return cached.p;
}

/** Same, for the agent's draft (its own style ids; re-read whenever the draft changes). */
let draftCached: { id: string; p: Promise<WorkbookStyles | null> } | null = null;
export function draftStyleTable(key: string): Promise<WorkbookStyles | null> {
  if (draftCached?.id !== key) draftCached = { id: key, p: window.api.draftWorkbookStyles().catch(() => null) };
  return draftCached.p;
}

/** Styles calc-core created after the table was read (cell style + table style combinations). */
export function addStyles(table: WorkbookStyles, added: Array<[number, CellStyle]> | undefined): void {
  for (const [id, s] of added ?? []) table.styles[id] = s;
}
