/**
 * Owns the open workbook, its dashboard spec, undo history and persistence.
 * Both the IPC layer (user) and the MCP server (agent) go through here.
 */
import { EventEmitter } from 'node:events';
import { createHash, randomUUID } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, renameSync, writeFileSync } from 'node:fs';
import { basename, dirname, join, resolve as resolvePath } from 'node:path';
import type { CellAddress, CellState, OpsResult, ParityReport, SetCellResult, VbaModule, WorkbookOp } from '@contract';
import type { EngineCore, EngineWorkbook } from './core/remote';
import { cellToRef, parseCell, parseQualified, parseRange, rangeSize, splitSheet } from '@shared/a1';
import { componentRefs, DashboardSpec, emptySpec, type ComponentSpec, type LayoutItem, type NewComponentInput, type Rect } from '@shared/spec';
import type { CellPatch, DraftReview, HistoryState, ResolvedBinding, SaveOutcome, SavePrepare, StaleInfo, WorkbookSummary } from '@shared/ipc';
import { Draft } from './draft';
import type { ConfirmAnswer, ConfirmInput } from './confirmQueue';
import { applyAdd, applyLayout, applyMove, applyRemove, applyUpdate, buildComponent, layoutEqual } from './specStore';

interface HistoryEntry {
  label: string;
  undo(): void | Promise<unknown>;
  redo(): void | Promise<unknown>;
  /** Cell edits: "Sheet!A1" and when last applied, so slider drags fold into one step. */
  cell?: string;
  at?: number;
  /** Frees engine-side undo snapshots when the step leaves history. */
  dispose?(): void;
}

/** Undo steps holding whole-workbook snapshots (applyOps) kept at most; older steps are dropped. */
const MAX_SNAPSHOT_STEPS = 40;
/** Display range for an empty sheet (or around a new workbook's cells). */
const MIN_VIEW = { rows: 50, cols: 26 };

/** Order-independent identity of a cell state (edited-cell tracking). */
function stateKey(st: CellState): string {
  return JSON.stringify(st, Object.keys(st).sort());
}

export type ConfirmFn = (req: ConfirmInput) => Promise<ConfirmAnswer>;

/** Consecutive coalescing edits of one cell within this window form one undo step. */
const COALESCE_MS = 2000;

export function hashBytes(bytes: Uint8Array): string {
  return createHash('sha256').update(bytes).digest('hex');
}

interface SourceRecord {
  path: string;
  /** SHA-256 of the file the saved dashboard and Claude session were built against. */
  contentHash?: string;
}

export interface SessionEvents {
  spec: [DashboardSpec];
  cells: [CellPatch];
  history: [HistoryState];
  workbook: [WorkbookSummary | null];
  'engine-error': [string];
}

export class AppSession extends EventEmitter<SessionEvents> {
  workbook: EngineWorkbook | null = null;
  summary: WorkbookSummary | null = null;
  spec: DashboardSpec | null = null;
  workDir: string | null = null;
  revision = 0;
  /** SHA-256 of the open file as it was read. */
  contentHash: string | null = null;
  /** Set when the saved dashboard/session were built against other file contents. */
  stale: StaleInfo | null = null;
  /** Parity of the file as opened. Never recomputed after edits. */
  private parity: ParityReport | null = null;
  /** Load-time parity reports by core kind + file hash, so reopening unchanged content reuses it. */
  private parityCache = new Map<string, ParityReport>();
  /** How many times the engine computed a parity report (diagnostics/tests). */
  parityRuns = 0;
  /**
   * Each edited cell's content as the file had it (a CellState key, or "input:<text>" when
   * the engine cannot capture states), and the cells that currently differ.
   */
  private originalInputs = new Map<string, string>();
  private edited = new Set<string>();
  private undoStack: HistoryEntry[] = [];
  private redoStack: HistoryEntry[] = [];
  // ---- building and saving
  /** Bumped by every change to the accepted workbook (edits, undo, redo); a save records it. */
  private changeCount = 0;
  private savedCount = 0;
  /** The file NextCell wrote last in this session (Save may write there again without asking). */
  private ownPath: string | null = null;
  formatRevision = 0;
  /** The agent's unaccepted changes. */
  draft: Draft | null = null;
  /** User's choice for a new workbook: agent changes skip the draft. */
  autoAccept = false;
  private draftChain: Promise<unknown> = Promise.resolve();
  private parityBasis: 'file' | 'new' | 'saved' = 'file';
  /** Set while accepted draft changes are applied (the replay that follows keeps only the rest). */
  private accepting = false;

  constructor(
    private core: EngineCore,
    private dataDir: string,
    public confirm: ConfirmFn = async () => 'cancelled',
  ) {
    super();
  }

  async open(path: string): Promise<WorkbookSummary> {
    const contentHash = hashBytes(readFileSync(path));
    // Loads in a fresh engine process: if it crashes, the open workbook is untouched.
    const wb = await this.core.loadWorkbook(path);
    let parity: ParityReport, vba;
    const cacheKey = `${wb.coreKind}:${contentHash}`;
    try {
      // The file must not change between hashing it and the engine reading it.
      if (hashBytes(readFileSync(path)) !== contentHash) throw new Error(`${basename(path)} changed while it was being opened. Try again once it has finished saving.`);
      const cached = this.parityCache.get(cacheKey);
      const run = async () => {
        this.parityRuns++;
        return wb.parityReport();
      };
      [parity, vba] = await Promise.all([cached ?? run(), wb.vbaInventory()]);
    } catch (err) {
      wb.close();
      throw err;
    }
    this.parityCache.set(cacheKey, parity);
    return this.adopt(wb, path, contentHash, parity, vba, 'file');
  }

  /** An empty workbook with one sheet; not a file until saved. Parity has nothing to check against. */
  async newWorkbook(): Promise<WorkbookSummary> {
    if (!this.core.newWorkbook) throw new Error('This calculation engine cannot create new workbooks.');
    const wb = await this.core.newWorkbook();
    let parity: ParityReport;
    try {
      parity = await wb.parityReport();
    } catch (err) {
      wb.close();
      throw err;
    }
    return this.adopt(wb, '', `new:${randomUUID()}`, parity, [], 'new');
  }

  private workDirFor(path: string, contentHash: string): string {
    const dirId = path ? createHash('sha1').update(path).digest('hex').slice(0, 16) : `new-${contentHash.slice(4, 20)}`;
    return join(this.dataDir, 'workbooks', dirId);
  }

  private adopt(wb: EngineWorkbook, path: string, contentHash: string, parity: ParityReport, vba: VbaModule[], basis: 'file' | 'new'): WorkbookSummary {
    this.closeDraft();
    this.clearHistory();
    this.workbook?.close();
    this.workbook = wb;
    this.parity = parity;
    this.contentHash = contentHash;
    this.originalInputs.clear();
    this.edited.clear();
    this.changeCount = 0;
    this.savedCount = 0;
    this.ownPath = null;
    this.autoAccept = false;
    this.parityBasis = basis;
    wb.onLost((err) => this.lost(wb, err.message));
    this.workDir = this.workDirFor(path, contentHash);
    mkdirSync(this.workDir, { recursive: true });
    const fileName = path ? basename(path) : 'Untitled workbook';
    this.spec = this.loadSpec() ?? emptySpec(fileName.replace(/\.[^.]+$/, ''));
    this.stale = path ? this.checkStale(path, contentHash) : null;
    if (!this.stale && path) this.writeSource({ path, contentHash });
    this.summary = {
      id: wb.id,
      path,
      fileName,
      sheets: wb.getSheets(),
      definedNames: wb.definedNames(),
      coreKind: wb.coreKind,
      coreNote: wb.coreNote,
      contentHash,
      stale: this.stale,
      parity: {
        total: parity.totalFormulaCells,
        issues: parity.issues.length,
        unsupported: parity.unsupportedFunctions,
        counts: parity.counts,
        nearMatch: parity.nearMatchCount ?? parity.issues.filter((i) => i.nearMatch).length,
        arrayCells: parity.arrayCells ?? 0,
        unsupportedSheets: (parity.unsupportedSheets ?? []).map((s) => ({ name: s.name, kind: s.kind, formulaCount: s.formulaCount })),
        // A new workbook has no saved values, so caveats about them do not apply.
        caveats: basis === 'new' ? [] : (parity.provenance?.caveats ?? []),
      },
      styles: wb.supports.styles,
      editedCells: 0,
      vba: { modules: vba.length, procedures: vba.reduce((n, m) => n + m.procedures.length, 0) },
      isNew: basis === 'new',
      parityBasis: basis,
      dirty: false,
      formatRevision: this.formatRevision,
      canBuild: wb.supports.ops === true,
      draft: null,
      autoAccept: false,
    };
    this.emit('workbook', this.summary);
    this.emit('spec', this.spec);
    this.emitHistory();
    return this.summary;
  }

  /**
   * The working folder is keyed by path. If the file at that path now has other
   * contents (rows inserted, another model saved over it), the saved tiles may
   * point at the wrong cells and the saved conversation describes another file.
   */
  private checkStale(path: string, contentHash: string): StaleInfo | null {
    const dir = this.workDir!;
    const hasDashboard = (this.spec?.components.length ?? 0) > 0;
    let hadSession = false;
    try {
      hadSession = Boolean((JSON.parse(readFileSync(join(dir, 'session.json'), 'utf8')) as { sessionId?: string }).sessionId);
    } catch {
      /* none */
    }
    if (!hasDashboard && !hadSession) return null;
    let saved: SourceRecord | null = null;
    try {
      saved = JSON.parse(readFileSync(join(dir, 'source.json'), 'utf8')) as SourceRecord;
    } catch {
      /* none or unreadable */
    }
    if (saved?.contentHash === contentHash) return null;
    return { reason: saved?.contentHash ? 'changed' : 'unverified', savedHash: saved?.contentHash, hadSession };
  }

  private writeSource(rec: SourceRecord): void {
    if (!this.workDir) return;
    const p = join(this.workDir, 'source.json');
    writeFileSync(`${p}.tmp`, JSON.stringify(rec, null, 2));
    renameSync(`${p}.tmp`, p);
  }

  /**
   * Answer the stale banner. Both choices record the current hash; "rebuild"
   * also clears the dashboard (undoable). The caller starts a fresh agent session.
   */
  resolveStale(choice: 'keep' | 'rebuild'): void {
    if (!this.summary || !this.contentHash) throw new Error('No workbook is open.');
    this.writeSource({ path: this.summary.path, contentHash: this.contentHash });
    this.stale = null;
    this.summary = { ...this.summary, stale: null };
    if (choice === 'rebuild' && this.requireSpec().components.length) {
      const spec = this.requireSpec();
      this.commitSpec('Clear dashboard to rebuild', { ...spec, layout: [], components: [] });
    }
    this.emit('workbook', this.summary);
  }

  /** The parity report of the file as opened. */
  parityReport(): ParityReport {
    this.requireWorkbook();
    if (!this.parity) throw new Error('No parity report for this workbook.');
    return this.parity;
  }

  get editedCells(): number {
    return this.edited.size;
  }

  /** The engine process died after the workbook was loaded: drop it and tell the user. */
  private lost(wb: EngineWorkbook, message: string): void {
    if (this.workbook !== wb) return;
    this.workbook = null;
    this.summary = null;
    this.spec = null;
    this.parity = null;
    this.stale = null;
    this.contentHash = null;
    this.draft = null;
    this.clearHistory();
    this.emit('engine-error', message);
    this.emit('workbook', null);
    this.emitHistory();
  }

  requireWorkbook(): EngineWorkbook {
    if (!this.workbook) throw new Error('No workbook is open. Ask the user to drop an .xlsx file onto the app.');
    return this.workbook;
  }
  requireSpec(): DashboardSpec {
    if (!this.spec) throw new Error('No workbook is open.');
    return this.spec;
  }

  // ---------- persistence ----------
  private specPath(): string {
    return join(this.workDir!, 'dashboard.json');
  }
  private loadSpec(): DashboardSpec | null {
    const p = this.specPath();
    if (!existsSync(p)) return null;
    try {
      const parsed = DashboardSpec.safeParse(JSON.parse(readFileSync(p, 'utf8')));
      if (parsed.success) return parsed.data;
      renameSync(p, `${p}.invalid-${Date.now()}`);
    } catch {
      /* fall through */
    }
    return null;
  }
  private saveSpec(): void {
    if (!this.workDir || !this.spec) return;
    const tmp = `${this.specPath()}.tmp`;
    writeFileSync(tmp, JSON.stringify(this.spec, null, 2));
    renameSync(tmp, this.specPath());
  }

  // ---------- history ----------
  private push(entry: HistoryEntry): void {
    this.undoStack.push(entry);
    if (this.undoStack.length > 200) this.undoStack.shift()?.dispose?.();
    // Whole-workbook snapshots are large: keep the newest few; older steps go (with everything before them).
    const heavy = this.undoStack.filter((e) => e.dispose);
    if (heavy.length > MAX_SNAPSHOT_STEPS) {
      const cut = this.undoStack.indexOf(heavy[heavy.length - MAX_SNAPSHOT_STEPS - 1]);
      for (const e of this.undoStack.splice(0, cut + 1)) e.dispose?.();
    }
    for (const e of this.redoStack) e.dispose?.();
    this.redoStack = [];
    this.emitHistory();
  }
  private clearHistory(): void {
    for (const e of [...this.undoStack, ...this.redoStack]) e.dispose?.();
    this.undoStack = [];
    this.redoStack = [];
  }
  history(): HistoryState {
    return {
      canUndo: this.undoStack.length > 0,
      canRedo: this.redoStack.length > 0,
      undoLabel: this.undoStack.at(-1)?.label,
      redoLabel: this.redoStack.at(-1)?.label,
    };
  }
  private emitHistory(): void {
    this.emit('history', this.history());
  }
  async undo(): Promise<void> {
    const e = this.undoStack.pop();
    if (!e) return;
    this.redoStack.push(e);
    this.emitHistory();
    await e.undo();
  }
  async redo(): Promise<void> {
    const e = this.redoStack.pop();
    if (!e) return;
    this.undoStack.push(e);
    this.emitHistory();
    await e.redo();
  }

  private setSpec(next: DashboardSpec): void {
    this.spec = next;
    this.saveSpec();
    this.emit('spec', next);
  }
  private commitSpec(label: string, next: DashboardSpec): void {
    const before = this.requireSpec();
    this.setSpec(next);
    this.push({ label, undo: () => this.setSpec(before), redo: () => this.setSpec(next) });
  }

  // ---------- bindings ----------
  /** Resolve a binding ref to a sheet + range. Throws a helpful error. */
  resolve(ref: string, wb: EngineWorkbook = this.requireWorkbook()): ResolvedBinding {
    const sheets = wb.getSheets();
    const trimmed = ref.trim();
    const name = wb.definedNames().find((n) => n.name.toLowerCase() === trimmed.toLowerCase());
    if (name) {
      const { sheet, rest } = splitSheet(name.refersTo);
      const r = parseRange(rest.replace(/\$/g, ''));
      if (sheet && r) return { sheet: this.canonicalSheet(sheet, wb), range: rest.replace(/\$/g, '') };
    }
    const whole = sheets.find((s) => s.name.toLowerCase() === trimmed.replace(/^'|'$/g, '').toLowerCase());
    if (whole) {
      if (!whole.usedRange) throw new Error(`Sheet "${whole.name}" is empty`);
      return { sheet: whole.name, range: whole.usedRange };
    }
    const q = parseQualified(trimmed);
    if (!q) throw new Error(`"${ref}" is not a cell, range, sheet or defined name. Use e.g. "Summary!B2" or "Holdings!A1:F9".`);
    if (!q.sheet) {
      if (sheets.length === 1) return { sheet: sheets[0].name, range: q.text };
      throw new Error(`"${ref}" needs a sheet name, e.g. "${sheets[0]?.name ?? 'Sheet1'}!${q.text}"`);
    }
    return { sheet: this.canonicalSheet(q.sheet, wb), range: q.text };
  }
  canonicalSheet(name: string, wb: EngineWorkbook = this.requireWorkbook()): string {
    const sheets = wb.getSheets();
    const hit = sheets.find((s) => s.name === name) ?? sheets.find((s) => s.name.toLowerCase() === name.toLowerCase());
    if (!hit) {
      const inDraft = wb === this.workbook && this.draft?.wb.getSheets().some((s) => s.name.toLowerCase() === name.toLowerCase());
      if (inDraft) throw new Error(`Sheet "${name}" exists only in the agent's draft. The user must accept the draft (Review in the draft bar) before the dashboard can use it.`);
      throw new Error(`Unknown sheet "${name}". Sheets: ${sheets.map((s) => s.name).join(', ')}`);
    }
    return hit.name;
  }

  private validateBindings(c: ComponentSpec): void {
    for (const ref of componentRefs(c)) {
      const r = this.resolve(ref);
      const size = rangeSize(parseRange(r.range)!);
      const cells = size.rows * size.cols;
      if (cells > 5000) throw new Error(`Range ${ref} has ${cells} cells; bind at most 5000`);
    }
    if (c.type === 'kpi') {
      const r = parseRange(this.resolve(c.binding).range)!;
      if (r.start.row !== r.end.row || r.start.col !== r.end.col) throw new Error(`kpi binding must be a single cell, got ${c.binding}`);
    }
    if (c.type === 'chart') {
      const parts = (Array.isArray(c.binding) ? c.binding : [c.binding]).map((b) => rangeSize(parseRange(this.resolve(b).range)!));
      if (parts.length > 1 && parts.some((p) => p.rows !== parts[0].rows))
        throw new Error(`chart ranges must have the same number of rows (got ${parts.map((p) => p.rows).join(', ')})`);
      const cols = parts.reduce((n, p) => n + p.cols, 0);
      if (parts[0].rows < 2 && cols < 2) throw new Error('chart binding needs at least two rows or columns');
    }
  }

  // ---------- spec mutations ----------
  addComponent(input: NewComponentInput, label = 'Add component'): { component: ComponentSpec; rect: LayoutItem } {
    const spec = this.requireSpec();
    const built = buildComponent(spec, input);
    this.validateBindings(built.component);
    this.commitSpec(`${label} ${built.component.id}`, applyAdd(spec, built.component, built.rect));
    return built;
  }
  updateComponent(id: string, patch: Record<string, unknown>): ComponentSpec {
    const { next, component } = applyUpdate(this.requireSpec(), id, patch);
    this.validateBindings(component);
    this.commitSpec(`Edit ${id}`, next);
    return component;
  }
  removeComponent(id: string): void {
    this.commitSpec(`Remove ${id}`, applyRemove(this.requireSpec(), id));
  }
  moveComponent(id: string, rect: Partial<Rect>): LayoutItem {
    const next = applyMove(this.requireSpec(), id, rect);
    this.commitSpec(`Move ${id}`, next);
    return next.layout.find((l) => l.id === id)!;
  }
  updateLayout(layout: LayoutItem[]): void {
    const spec = this.requireSpec();
    const next = applyLayout(spec, layout);
    if (layoutEqual(spec.layout, next.layout)) return;
    this.commitSpec('Rearrange', next);
  }
  setTitle(title: string): void {
    const spec = this.requireSpec();
    this.commitSpec('Rename dashboard', { ...spec, title });
  }

  // ---------- cells ----------
  async cellInput(sheet: string, ref: string): Promise<string> {
    const c = await this.requireWorkbook().getCell(sheet, ref);
    if (c.formula) return c.formula;
    if (c.type === 'empty' || c.value === null) return '';
    if (c.type === 'boolean') return c.value ? 'TRUE' : 'FALSE';
    return String(c.value);
  }

  /**
   * Apply an edit (undoable) and broadcast the changed cells. With coalesce, a
   * run of edits to one cell (a slider drag) becomes a single undo step that
   * restores the value from before the drag.
   *
   * Undo and redo put back the cell's exact captured state (getCellState /
   * restoreCellState): text "00123" stays text, a number format the edit changed
   * comes back. Only an engine without those methods falls back to re-typing the
   * previous input.
   */
  async setCell(sheet: string, ref: string, input: string, opts: { coalesce?: boolean } = {}): Promise<{ changed: CellAddress[] }> {
    const wb = this.requireWorkbook();
    const s = this.canonicalSheet(sheet);
    const r = ref.replace(/\$/g, '').toUpperCase();
    if (!parseCell(r)) throw new Error(`"${ref}" is not a single cell reference`);
    const key = `${s}!${r}`;
    const exact = wb.supports.cellState;
    const beforeState = exact ? await wb.getCellState(s, r) : null;
    const before = beforeState ? '' : await this.cellInput(s, r);
    if (!this.originalInputs.has(key)) this.originalInputs.set(key, beforeState ? stateKey(beforeState) : `input:${before}`);
    const settle = async (res: SetCellResult, typed?: string): Promise<SetCellResult> => {
      if (this.workbook !== wb) return res;
      const now = exact ? await wb.getCellState(s, r).then((st) => (st ? stateKey(st) : null)) : `input:${typed}`;
      if (this.workbook !== wb) return res;
      if (now === this.originalInputs.get(key)) this.edited.delete(key);
      else this.edited.add(key);
      if (this.summary) this.summary = { ...this.summary, editedCells: this.edited.size };
      this.revision++;
      this.emit('cells', { changed: res.changed, revision: this.revision, editedCells: this.edited.size });
      this.baseChanged(false);
      return res;
    };
    const type = async (value: string) => settle(await wb.setCell(s, r, value), value);
    const restore = async (st: CellState) => settle(await wb.restoreCellState(s, r, st));
    const res = await type(input);
    const afterState = beforeState ? await wb.getCellState(s, r) : null;
    const undo = beforeState ? () => restore(beforeState) : () => type(before);
    const redo = afterState ? () => restore(afterState) : () => type(input);
    const last = this.undoStack.at(-1);
    if (opts.coalesce && last?.cell === key && last.at !== undefined && Date.now() - last.at < COALESCE_MS && !this.redoStack.length) {
      last.redo = redo;
      last.at = Date.now();
    } else this.push({ label: `Edit ${key}`, undo, redo, cell: key, at: Date.now() });
    return { changed: res.changed };
  }

  /**
   * The text labels around a binding as the workbook is now, so the user can
   * check a tile still points at what its title says: for a cell, the nearest
   * text to its left and above; for a range, its first row.
   */
  async bindingLabel(ref: string): Promise<string> {
    const wb = this.requireWorkbook();
    const b = this.resolve(ref);
    const rng = parseRange(b.range)!;
    const text = (c: { type: string; value: unknown } | undefined) => (c && c.type === 'string' && String(c.value).trim() ? String(c.value).trim() : null);
    const clip = (t: string, n = 40) => (t.length > n ? `${t.slice(0, n - 1)}…` : t);
    if (rng.start.row === rng.end.row && rng.start.col === rng.end.col) {
      const { row, col } = rng.start;
      let left: string | null = null;
      let above: string | null = null;
      if (col > 0) {
        const from = Math.max(0, col - 12);
        const cells = (await wb.getCells(b.sheet, `${cellToRef({ row, col: from })}:${cellToRef({ row, col: col - 1 })}`))[0] ?? [];
        for (let i = cells.length - 1; i >= 0 && !left; i--) left = text(cells[i]);
      }
      if (row > 0) {
        const from = Math.max(0, row - 15);
        const cells = await wb.getCells(b.sheet, `${cellToRef({ row: from, col })}:${cellToRef({ row: row - 1, col })}`);
        for (let i = cells.length - 1; i >= 0 && !above; i--) above = text(cells[i]?.[0]);
      }
      const parts = [left && `row “${clip(left)}”`, above && `column “${clip(above)}”`].filter(Boolean);
      return parts.length ? parts.join(' · ') : 'no text label next to this cell';
    }
    const lastCol = Math.min(rng.end.col, rng.start.col + 5);
    const head = ((await wb.getCells(b.sheet, `${cellToRef(rng.start)}:${cellToRef({ row: rng.start.row, col: lastCol })}`))[0] ?? []).map(text).filter((t): t is string => Boolean(t));
    return head.length ? `first row “${clip(head.map((h) => clip(h, 24)).join(' | '), 90)}”${rng.end.col > lastCol ? ' …' : ''}` : 'no text in the first row';
  }

  close(): void {
    this.closeDraft();
    this.workbook?.close();
    this.workbook = null;
  }

  // ---------- building: operations on the accepted workbook ----------
  get dirty(): boolean {
    return this.changeCount !== this.savedCount;
  }

  /**
   * Apply a batch of operations to the accepted workbook as one undo step (whole-workbook
   * snapshots, kept in the engine process). Atomic: on error nothing changed.
   */
  async applyOps(ops: WorkbookOp[], label: string): Promise<OpsResult> {
    const wb = this.requireWorkbook();
    if (!wb.supports.ops) throw new Error('This calculation engine cannot build or restructure workbooks.');
    const res = await wb.applyOps(ops);
    let undoId = res.undoId;
    let redoId: number | undefined;
    const settle = (r: OpsResult) => {
      if (this.workbook !== wb) return;
      this.revision++;
      this.emit('cells', { changed: r.changed, revision: this.revision, editedCells: this.edited.size });
      this.baseChanged(r.format || r.structure);
    };
    settle(res);
    this.push({
      label,
      undo: async () => {
        if (undoId === undefined) throw new Error('This step can no longer be undone.');
        const r = await wb.restoreSnapshot(undoId);
        if (redoId !== undefined) wb.dropSnapshots([redoId]);
        redoId = r.undoId;
        settle(r);
      },
      redo: async () => {
        if (redoId === undefined) throw new Error('This step can no longer be redone.');
        const r = await wb.restoreSnapshot(redoId);
        if (undoId !== undefined) wb.dropSnapshots([undoId]);
        undoId = r.undoId;
        settle(r);
      },
      dispose: () => wb.dropSnapshots([undoId, redoId].filter((x): x is number => x !== undefined)),
    });
    return res;
  }

  /** The accepted workbook changed: dirty flag, summary, and the draft is replayed onto it. */
  private baseChanged(format: boolean): void {
    this.changeCount++;
    if (format) this.formatRevision++;
    if (this.draft && !this.accepting) void this.rebaseDraft();
    else this.refreshSummary();
  }

  /** Re-announce the workbook (sheets, names, dirty, draft) to the renderer. */
  refreshSummary(): void {
    const wb = this.workbook;
    if (!wb || !this.summary) return;
    this.summary = {
      ...this.summary,
      sheets: wb.getSheets(),
      definedNames: wb.definedNames(),
      editedCells: this.edited.size,
      dirty: this.dirty,
      formatRevision: this.formatRevision,
      draft: this.draft && this.draft.changes.length ? this.draft.info(wb) : null,
      autoAccept: this.autoAccept,
    };
    this.emit('workbook', this.summary);
  }

  /** Range a sheet tab shows: the used range, padded for new workbooks and empty sheets. */
  sheetRange(sheet: string, view?: 'draft'): ResolvedBinding {
    const wb = view === 'draft' && this.draft ? this.draft.wb : this.requireWorkbook();
    const name = this.canonicalSheet(sheet, wb);
    const info = wb.getSheets().find((s) => s.name === name)!;
    const pad = this.summary?.isNew || !info.usedRange || view === 'draft';
    if (!pad) return { sheet: name, range: info.usedRange! };
    const rows = Math.max(info.rowCount, MIN_VIEW.rows), cols = Math.max(info.columnCount, MIN_VIEW.cols);
    return { sheet: name, range: `A1:${cellToRef({ row: rows - 1, col: cols - 1 })}` };
  }

  // ---------- the agent's draft ----------
  /** What agent reads see: the draft when there is one. Waits for a pending replay. */
  async agentWorkbook(): Promise<EngineWorkbook> {
    await this.draftChain.catch(() => {});
    return this.draft?.wb ?? this.requireWorkbook();
  }

  /** Whether agent edits go to the draft (true) or straight to the accepted workbook (auto-accept). */
  get draftMode(): boolean {
    return !(this.autoAccept && this.summary?.isNew);
  }

  /** A single set_cell keeps its confirmation unless a draft review session is active or auto-accept is on. */
  get agentEditsSkipConfirm(): boolean {
    return Boolean((this.draft && this.draft.changes.length) || (this.autoAccept && this.summary?.isNew));
  }

  private serial<T>(fn: () => Promise<T>): Promise<T> {
    const p = this.draftChain.catch(() => {}).then(fn);
    this.draftChain = p;
    return p;
  }

  /**
   * Agent edits: into the draft (default), or applied directly when the user turned on
   * auto-accept for this new workbook. Atomic either way.
   */
  agentApply(ops: WorkbookOp[], label: string): Promise<{ drafted: boolean; changed: CellAddress[]; written: CellAddress[] }> {
    return this.serial(async () => {
      const base = this.requireWorkbook();
      if (!base.supports.ops) throw new Error('This calculation engine cannot build or restructure workbooks.');
      if (!this.draftMode) {
        const res = await this.applyOps(ops, `Agent: ${label}`);
        return { drafted: false, changed: res.changed, written: res.written };
      }
      if (!this.draft) this.draft = new Draft(await base.clone());
      try {
        const { change, changed } = await this.draft.add(label, ops);
        return { drafted: true, changed, written: change.written };
      } finally {
        if (this.draft && !this.draft.changes.length) this.closeDraft();
        this.revision++;
        this.emit('cells', { changed: [], revision: this.revision, editedCells: this.edited.size });
        this.refreshSummary();
      }
    });
  }

  private rebaseDraft(keep?: (id: number) => boolean): Promise<void> {
    return this.serial(async () => {
      const base = this.workbook;
      if (!this.draft || !base) return this.refreshSummary();
      await this.draft.rebase(base, keep ? (c) => keep(c.id) : undefined);
      if (!this.draft.changes.length) this.closeDraft();
      this.revision++;
      this.emit('cells', { changed: [], revision: this.revision, editedCells: this.edited.size });
      this.refreshSummary();
    });
  }

  private closeDraft(): void {
    this.draft?.close();
    this.draft = null;
  }

  async draftReview(): Promise<DraftReview | null> {
    return this.serial(async () => (this.draft && this.workbook ? this.draft.review(this.workbook) : null));
  }

  /** Accept all change sets (or the listed ones, in order) as one undo step; the rest stay in the draft. */
  async acceptDraft(ids?: number[]): Promise<void> {
    await this.draftChain.catch(() => {});
    const draft = this.draft;
    if (!draft) throw new Error('There is no draft to accept.');
    const chosen = draft.changes.filter((c) => !ids || ids.includes(c.id));
    if (!chosen.length) throw new Error('Select at least one change to accept.');
    const cells = new Set(chosen.flatMap((c) => c.written.map((a) => `${a.sheet}!${a.ref}`))).size;
    this.accepting = true;
    try {
      await this.applyOps(
        chosen.flatMap((c) => c.ops),
        `Accept agent changes (${chosen.length === draft.changes.length ? 'all' : `${chosen.length} of ${draft.changes.length}`}, ${cells} cell${cells === 1 ? '' : 's'})`,
      );
    } catch (e) {
      const msg = (e as Error).message;
      throw new Error(ids ? `The selected changes cannot be accepted on their own (nothing was accepted): ${msg} Select the earlier changes they build on as well.` : `Nothing was accepted: ${msg}`);
    } finally {
      this.accepting = false;
    }
    if (ids && chosen.length < draft.changes.length) {
      // A partial accept must give the values the user reviewed: cells that depend on changes left
      // in the draft (a formula naming a sheet that is not accepted) would compute differently.
      const later = new Set(draft.changes.filter((c) => !chosen.includes(c)).flatMap((c) => c.written.map((a) => `${a.sheet}!${a.ref}`)));
      const base = this.requireWorkbook();
      const differ: string[] = [];
      for (const a of chosen.flatMap((c) => c.written).slice(0, 2000)) {
        if (later.has(`${a.sheet}!${a.ref}`) || differ.length >= 5) continue;
        const [x, y] = await Promise.all([base.getCell(a.sheet, a.ref).catch(() => null), draft.wb.getCell(a.sheet, a.ref).catch(() => null)]);
        if (x && y && (x.type !== y.type || x.value !== y.value)) differ.push(`${a.sheet}!${a.ref} (${x.formatted || 'empty'} instead of ${y.formatted || 'empty'})`);
      }
      if (differ.length) {
        const step = this.undoStack.pop();
        await step?.undo();
        step?.dispose?.();
        this.emitHistory();
        throw new Error(`Nothing was accepted: on their own the selected changes would compute differently from the draft at ${differ.join(', ')}. They build on changes you did not select; select those as well.`);
      }
    }
    // applyOps → baseChanged → rebase; keep only what was not accepted.
    const accepted = new Set(chosen.map((c) => c.id));
    await this.rebaseDraft((id) => !accepted.has(id));
  }

  async discardDraft(ids?: number[]): Promise<void> {
    await this.draftChain.catch(() => {});
    if (!this.draft) return;
    if (!ids) {
      this.closeDraft();
      this.revision++;
      this.emit('cells', { changed: [], revision: this.revision, editedCells: this.edited.size });
      this.refreshSummary();
      return;
    }
    const drop = new Set(ids);
    await this.rebaseDraft((id) => !drop.has(id));
  }

  /** The user's choice, for new workbooks only. Never reachable from the agent's tools. */
  setAutoAccept(on: boolean): void {
    if (on && !this.summary?.isNew) throw new Error('Auto-accept is only available for a new workbook.');
    this.autoAccept = on;
    this.refreshSummary();
  }

  // ---------- saving ----------
  async savePrepare(): Promise<SavePrepare> {
    const wb = this.requireWorkbook();
    const s = this.summary!;
    const preview = await wb.savePreview();
    const macro = preview.macroEnabled || /\.xlsm$/i.test(s.path);
    return {
      isNew: !!s.isNew,
      fileName: s.fileName,
      path: s.path,
      losses: preview.losses,
      macroEnabled: macro,
      canOverwrite: !s.isNew && !macro && /\.xlsx$/i.test(s.path),
      ownPath: !!s.path && this.ownPath === s.path,
      draftChanges: this.draft?.changes.length ?? 0,
      formulaCells: preview.formulaCells,
    };
  }

  /**
   * Write the accepted workbook to `target` (.xlsx). calc-core writes a temporary file, reads it
   * back with its own reader, compares every cell, formula and name, and only then replaces the
   * target. The saved file is then opened in a separate engine process for its parity check, and
   * the session continues on the saved file (undo history and the draft are kept).
   */
  async saveTo(target: string, opts: { allowOriginal?: boolean } = {}): Promise<SaveOutcome> {
    const wb = this.requireWorkbook();
    const s = this.summary!;
    const path = resolvePath(target);
    if (!/\.xlsx$/i.test(path)) throw new Error('NextCell saves .xlsx files only.');
    if (s.path && resolvePath(s.path) === path && !opts.allowOriginal && this.ownPath !== path) throw new Error('Saving over the original file needs the explicit "Overwrite original" choice.');
    await wb.saveAs(path);
    const v = await wb.verifySaved(path);
    if (v.mismatches.length || v.packageProblems.length) throw new Error(`The saved file did not read back correctly: ${[...v.packageProblems, ...v.mismatches].slice(0, 3).join('; ')}`);
    const bytes = readFileSync(path);
    const contentHash = hashBytes(bytes);
    // Independent check: open the saved file in a fresh engine process and compare its formulas with the values just written.
    const re = await this.core.loadWorkbook(path);
    let parity: ParityReport;
    try {
      parity = await re.parityReport();
    } finally {
      re.close();
    }
    if (this.workbook !== wb) throw new Error('The workbook was closed while saving.');
    this.parityCache.set(`${wb.coreKind}:${contentHash}`, parity);
    this.parity = parity;
    this.parityBasis = 'saved';
    this.contentHash = contentHash;
    this.originalInputs.clear();
    this.edited.clear();
    this.savedCount = this.changeCount;
    this.ownPath = path;
    // The dashboard goes with the saved file (reopening it finds the dashboard).
    const dir = this.workDirFor(path, contentHash);
    mkdirSync(dir, { recursive: true });
    this.workDir = dir;
    this.stale = null;
    this.saveSpec();
    this.writeSource({ path, contentHash });
    this.summary = {
      ...s,
      path,
      fileName: basename(path),
      contentHash,
      stale: null,
      isNew: false,
      parityBasis: 'saved',
      parity: {
        total: parity.totalFormulaCells,
        issues: parity.issues.length,
        unsupported: parity.unsupportedFunctions,
        counts: parity.counts,
        nearMatch: parity.nearMatchCount ?? parity.issues.filter((i) => i.nearMatch).length,
        arrayCells: parity.arrayCells ?? 0,
        unsupportedSheets: (parity.unsupportedSheets ?? []).map((u) => ({ name: u.name, kind: u.kind, formulaCount: u.formulaCount })),
        caveats: parity.provenance?.caveats ?? [],
      },
      vba: { modules: 0, procedures: 0 },
    };
    // Auto-accept was for a new workbook only.
    this.autoAccept = false;
    this.refreshSummary();
    return {
      path,
      fileName: basename(path),
      cellsCompared: v.cellsCompared,
      formulaCells: v.formulaCells,
      parity: { total: parity.totalFormulaCells, match: parity.counts.match, issues: parity.issues.length },
    };
  }

  /** Default folder and name for "Save a copy". */
  suggestedSavePath(home: string): string {
    const s = this.summary;
    if (!s || !s.path) return join(home, `${(this.spec?.title || 'Untitled workbook').replace(/[\\/:*?"<>|]/g, '-')}.xlsx`);
    const stem = basename(s.path).replace(/\.[^.]+$/, '');
    return join(dirname(s.path), this.ownPath === s.path ? `${stem}.xlsx` : `${stem} (NextCell).xlsx`);
  }
}
