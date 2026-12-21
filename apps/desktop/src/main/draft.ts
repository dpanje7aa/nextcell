/**
 * The agent's draft: a copy of the accepted workbook (same engine process) that agent edits go
 * to until the user accepts them. Dashboard tiles, saved files and parity read only the accepted
 * workbook; the draft is visible in sheet views (highlighted) and in the review dialog.
 *
 * The draft is a list of change sets (one per agent tool call) replayed onto a fresh copy of the
 * accepted workbook whenever that changes (the user edits a cell, undoes, accepts part of the
 * draft). A change set that no longer applies is dropped and the user is told which.
 */
import type { CellAddress, WorkbookOp } from '@contract';
import type { DraftChangeView, DraftInfo, DraftReview, DraftReviewCell } from '@shared/ipc';
import type { EngineWorkbook } from './core/remote';

export interface DraftChange {
  id: number;
  label: string;
  ops: WorkbookOp[];
  /** Cells the change set typed into (as of when it was applied). */
  written: CellAddress[];
  at: number;
}

/** Cells listed per sheet in the summary (for highlighting) and in a review. */
const MAX_CELLS_LISTED = 5000;

export class Draft {
  changes: DraftChange[] = [];
  /** Change sets dropped because they no longer applied after the accepted workbook changed. */
  notes: string[] = [];
  private seq = 1;

  constructor(public wb: EngineWorkbook) {}

  async add(label: string, ops: WorkbookOp[]): Promise<{ change: DraftChange; changed: CellAddress[] }> {
    const res = await this.wb.applyOps(ops);
    if (res.undoId !== undefined) this.wb.dropSnapshots([res.undoId]);
    const change: DraftChange = { id: this.seq++, label, ops, written: res.written, at: Date.now() };
    this.changes.push(change);
    return { change, changed: res.changed };
  }

  /** Replay the change sets onto a fresh copy of `base`; returns the ones that failed (dropped). */
  async rebase(base: EngineWorkbook, keep?: (c: DraftChange) => boolean): Promise<DraftChange[]> {
    const next = await base.clone();
    const kept: DraftChange[] = [];
    const dropped: DraftChange[] = [];
    for (const c of this.changes) {
      if (keep && !keep(c)) continue;
      try {
        const res = await next.applyOps(c.ops);
        if (res.undoId !== undefined) next.dropSnapshots([res.undoId]);
        kept.push({ ...c, written: res.written });
      } catch (e) {
        dropped.push(c);
        this.notes.push(`"${c.label}" no longer applies and was removed from the draft: ${(e as Error).message}`);
      }
    }
    this.wb.close();
    this.wb = next;
    this.changes = kept;
    return dropped;
  }

  close(): void {
    this.wb.close();
  }

  /** Distinct cells written, by sheet (current sheet names in the draft). */
  cellsBySheet(): Map<string, Set<string>> {
    const out = new Map<string, Set<string>>();
    for (const c of this.changes) {
      for (const a of c.written) {
        let s = out.get(a.sheet);
        if (!s) out.set(a.sheet, (s = new Set()));
        s.add(a.ref);
      }
    }
    return out;
  }

  info(base: EngineWorkbook): DraftInfo {
    const by = this.cellsBySheet();
    const baseSheets = new Set(base.getSheets().map((s) => s.name));
    const draftSheets = this.wb.getSheets();
    const inDraft = new Set(draftSheets.map((s) => s.name));
    // Sheets of the draft that are new, written to, or named by an operation (current names).
    const touched = new Set<string>([...by.keys()].filter((n) => inDraft.has(n)));
    for (const s of draftSheets) if (!baseSheets.has(s.name)) touched.add(s.name);
    for (const c of this.changes) for (const op of c.ops) for (const n of [(op as { sheet?: unknown }).sheet, (op as { name?: unknown }).name]) if (typeof n === 'string' && inDraft.has(n)) touched.add(n);
    const renamedAway = new Set(this.changes.flatMap((c) => c.ops.flatMap((op) => (op.op === 'renameSheet' ? [op.sheet] : []))));
    const removedSheets = [...baseSheets].filter((s) => !inDraft.has(s));
    let cells = 0;
    const cellsBySheet: Record<string, string[]> = {};
    for (const [sheet, set] of by) {
      cells += set.size;
      cellsBySheet[sheet] = [...set].slice(0, MAX_CELLS_LISTED);
    }
    return {
      changes: this.changes.length,
      cells,
      // A renamed sheet counts once (under its new name); a deleted one counts.
      sheets: touched.size + removedSheets.filter((s) => !renamedAway.has(s)).length,
      cellsBySheet,
      draftSheets,
      removedSheets,
      notes: this.notes.slice(-5),
    };
  }

  /** Old (accepted) → new (draft) for every written cell, grouped by sheet. */
  async review(base: EngineWorkbook): Promise<DraftReview> {
    const by = this.cellsBySheet();
    const baseSheets = new Set(base.getSheets().map((s) => s.name));
    const changeOf = new Map<string, number[]>();
    for (const c of this.changes) {
      for (const a of c.written) {
        const k = `${a.sheet}!${a.ref}`;
        const l = changeOf.get(k) ?? [];
        if (!l.includes(c.id)) l.push(c.id);
        changeOf.set(k, l);
      }
    }
    const sheets: DraftReview['sheets'] = [];
    let listed = 0, total = 0;
    for (const s of this.wb.getSheets()) {
      const refs = [...(by.get(s.name) ?? [])].sort(compareRefs);
      total += refs.length;
      const isNew = !baseSheets.has(s.name);
      if (!refs.length && !isNew) continue;
      const cells: DraftReviewCell[] = [];
      for (const ref of refs) {
        if (listed >= MAX_CELLS_LISTED) break;
        listed++;
        const now = await this.wb.getCell(s.name, ref);
        const old = isNew ? null : await base.getCell(s.name, ref).catch(() => null);
        cells.push({
          ref,
          old: old && !(old.type === 'empty' && !old.formula) ? { formatted: old.formatted, formula: old.formula } : null,
          new: now.type === 'empty' && !now.formula ? null : { formatted: now.formatted, formula: now.formula, error: now.type === 'error' },
          changes: changeOf.get(`${s.name}!${ref}`) ?? [],
        });
      }
      sheets.push({ sheet: s.name, isNew, cells, total: refs.length });
    }
    const changes: DraftChangeView[] = this.changes.map((c) => ({ id: c.id, label: c.label, at: c.at, cells: c.written.length, steps: c.ops.map(describeOp) }));
    return { changes, sheets, removedSheets: [...baseSheets].filter((n) => !this.wb.getSheets().some((s) => s.name === n)), listed, total, notes: this.notes.slice(-5) };
  }
}

function compareRefs(a: string, b: string): number {
  const pa = /^([A-Z]+)(\d+)$/.exec(a), pb = /^([A-Z]+)(\d+)$/.exec(b);
  if (!pa || !pb) return a.localeCompare(b);
  return Number(pa[2]) - Number(pb[2]) || pa[1].length - pb[1].length || pa[1].localeCompare(pb[1]);
}

const clip = (s: string, n = 60) => (s.length > n ? `${s.slice(0, n - 1)}…` : s);

/** One line per operation, for the review dialog (workbook text is shown as text, never as markup). */
export function describeOp(op: WorkbookOp): string {
  switch (op.op) {
    case 'addSheet':
      return `Add sheet "${op.name}"`;
    case 'renameSheet':
      return `Rename sheet "${op.sheet}" to "${op.name}"`;
    case 'deleteSheet':
      return `Delete sheet "${op.sheet}"`;
    case 'writeRange':
      return `Write ${op.sheet}!${op.range}`;
    case 'fillFormula':
      return `Fill ${op.sheet}!${op.range} with ${clip(op.formula)}`;
    case 'clearRange':
      return `Clear ${op.sheet}!${op.range}`;
    case 'defineName':
      return `Name ${op.name} = ${op.refersTo}${op.scope ? ` (local to ${op.scope})` : ''}`;
    case 'deleteName':
      return `Delete name ${op.name}`;
    case 'formatRange':
      return `Format ${op.sheet}!${op.range}: ${describeStyle(op)}`;
    case 'setColumnWidths':
      return `Column width ${op.sheet}!${op.columns} = ${op.width} characters`;
    case 'setRowHeights':
      return `Row height ${op.sheet}!${op.rows} = ${op.height} pt`;
    case 'mergeCells':
      return `Merge ${op.sheet}!${op.range}`;
    case 'unmergeCells':
      return `Unmerge ${op.sheet}!${op.range}`;
    case 'freezePanes':
      return `Freeze ${op.sheet}: ${op.rows} row${op.rows === 1 ? '' : 's'}, ${op.columns} column${op.columns === 1 ? '' : 's'}`;
    default:
      return String((op as { op?: unknown }).op);
  }
}

function describeStyle(op: Extract<WorkbookOp, { op: 'formatRange' }>): string {
  const s = op.style ?? {};
  const out: string[] = [];
  if (s.numberFormat !== undefined) out.push(`number format ${s.numberFormat}`);
  if (s.font?.bold !== undefined) out.push(s.font.bold ? 'bold' : 'not bold');
  if (s.font?.italic !== undefined) out.push(s.font.italic ? 'italic' : 'not italic');
  if (s.font?.color !== undefined) out.push(`font colour ${s.font.color ?? 'automatic'}`);
  if (s.font?.size !== undefined) out.push(`size ${s.font.size}`);
  if (s.fill !== undefined) out.push(`fill ${s.fill ?? 'none'}`);
  if (s.border) out.push('borders');
  if (op.outline !== undefined) out.push('outline border');
  if (s.hAlign) out.push(`align ${s.hAlign}`);
  if (s.vAlign) out.push(`vertical ${s.vAlign}`);
  if (s.wrap !== undefined) out.push(s.wrap ? 'wrap text' : 'no wrap');
  return out.join(', ') || 'formatting';
}
