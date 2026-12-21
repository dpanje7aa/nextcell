/**
 * Messages between the main process and the calc-engine child process
 * (core/worker.ts). One child per open workbook: a native abort while loading
 * a malformed file kills only that child, never the app.
 */
import type { DefinedName, LoadEstimate, LoadProgress, SheetInfo } from '@contract';

/** Workbook methods callable across the process boundary (all but registerUdf). */
export const REMOTE_METHODS = [
  'getSheets', 'getCell', 'getCells', 'setCell', 'recalc', 'precedents', 'dependents', 'definedNames',
  'parityReport', 'vbaInventory', 'exportPython', 'saveAs',
  // Optional contract members: the worker answers null when the core lacks them.
  'getCellState', 'restoreCellState', 'unsupportedSheets', 'provenance',
  'workbookStyles', 'sheetLayout', 'getStyles', 'formattingIssues',
  // Building and saving (optional; see calc-core CONTRACT-CHANGES.md). applyOps and
  // restoreSnapshot keep their undo snapshots in the engine process (see worker.ts).
  'applyOps', 'restoreSnapshot', 'savePreview', 'verifySaved',
] as const;
export type RemoteMethod = (typeof REMOTE_METHODS)[number];

export type ToWorker =
  /** progress: post { id, progress } before each load step (the reply still ends the request). */
  | { id: number; op: 'load'; path: string; progress?: boolean }
  /** The read-only view of the file as saved (answers null when the core has none). */
  | { id: number; op: 'preview'; path: string }
  /** Sizes from the zip directory and a memory estimate (answers EngineEstimate, or null when the core cannot estimate). */
  | { id: number; op: 'estimate'; path: string }
  /** A new, empty workbook (one sheet) instead of a file. */
  | { id: number; op: 'new' }
  /** target: a workbook handle in this process (0 = the loaded one; others from 'clone'). */
  | { id: number; op: 'call'; method: RemoteMethod; args: unknown[]; target?: number }
  /** An independent copy of a workbook in the same process (the agent's draft); answers { handle, sheets, definedNames }. */
  | { id: number; op: 'clone'; target?: number }
  /** Close a cloned handle (never 0). */
  | { id: number; op: 'dispose'; target: number }
  /** Free undo snapshots kept by applyOps / restoreSnapshot. */
  | { id: number; op: 'drop-snapshots'; ids: number[] };

export interface LoadResult {
  id: string;
  path: string;
  coreKind: 'real' | 'fake';
  coreNote?: string;
  sheets: SheetInfo[];
  definedNames: DefinedName[];
  /** Optional workbook methods the loaded core implements. */
  supports: { cellState: boolean; styles: boolean; ops?: boolean };
  /** A new workbook that is not a file yet. */
  isNew?: boolean;
  /** The read-only view from CalcCore.previewWorkbook. */
  preview?: boolean;
  /** V8 heap limit of the engine process, in MB. */
  heapLimitMB?: number;
}

/** LoadEstimate plus the engine process's own heap limit (what the estimate is weighed against). */
export type EngineEstimate = LoadEstimate & { heapLimitMB?: number };

export type FromWorker =
  | { id: number; ok: true; result: unknown; sheets?: SheetInfo[]; definedNames?: DefinedName[] }
  | { id: number; ok: false; error: string }
  /** A load step is starting (not a reply: the request stays open). */
  | { id: number; progress: LoadProgress };
