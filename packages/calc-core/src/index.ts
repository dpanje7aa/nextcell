export * from './contract.js';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import type { CalcCore, LoadOptions, Workbook } from './contract.js';
import { estimateLoad, PreviewWorkbook } from './preview.js';
import { blankWorkbookXlsx } from './xlsx/template.js';
import type { EngineFactory } from './engine/engine.js';
import { ironCalcFactory } from './engine/ironcalc.js';
import { WorkbookImpl } from './workbook.js';

export interface CalcCoreOptions {
  /** Engine to use; defaults to IronCalc. */
  engine?: EngineFactory;
}

export function createCalcCore(options: CalcCoreOptions = {}): CalcCore {
  const factory = options.engine ?? ironCalcFactory;
  return {
    async loadWorkbook(path: string, opts?: LoadOptions): Promise<Workbook> {
      return opts?.onProgress ? WorkbookImpl.loadAsync(path, factory, opts) : WorkbookImpl.load(path, factory);
    },
    async previewWorkbook(path: string): Promise<Workbook> {
      return PreviewWorkbook.load(path);
    },
    estimateLoad,
    async newWorkbook(): Promise<Workbook> {
      // Loaded from a blank package like any file, so reader, style layer and engine agree.
      const dir = mkdtempSync(join(tmpdir(), 'nextcell-new-'));
      const path = join(dir, 'New workbook.xlsx');
      try {
        writeFileSync(path, blankWorkbookXlsx());
        return WorkbookImpl.load(path, factory, { isNew: true });
      } finally {
        rmSync(dir, { recursive: true, force: true });
      }
    },
  };
}

export type { Engine, EngineFactory, EngineValue } from './engine/engine.js';
export { ironCalcFactory } from './engine/ironcalc.js';
export { readXlsx } from './xlsx/reader.js';
export { estimateLoad, PreviewWorkbook } from './preview.js';
export { blankWorkbookXlsx } from './xlsx/template.js';
export { packageProblems, packageFeatures } from './xlsx/package.js';
export type { RawWorkbook, RawSheet, RawCell, RawValue } from './xlsx/reader.js';
