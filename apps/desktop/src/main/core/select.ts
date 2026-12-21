/**
 * The one seam that picks the calc core.
 *
 * - CALC_CORE unset or "real": @app/calc-core. If it cannot be loaded, this
 *   throws a readable error: the app opens nothing rather than showing numbers
 *   that did not come from the file.
 * - CALC_CORE=fake: the in-memory test fake (canned data, ignores the file).
 *   Only for tests; the app shows a "TEST DATA" banner whenever it is active.
 *   The fake module is imported only in this case, so a normal launch never
 *   loads it.
 */
import type { CalcCore } from '@contract';

export interface SelectedCore {
  core: CalcCore;
  kind: 'real' | 'fake';
  note?: string;
}

export const FAKE_CORE_NOTE = 'TEST DATA: CALC_CORE=fake is set, so NextCell is using its built-in test workbook. These numbers are canned test values and do not come from the file you opened.';

type CalcCoreModule = { createCalcCore?: () => CalcCore | Promise<CalcCore> };

export async function selectCore(
  mode = process.env.CALC_CORE,
  importReal: () => Promise<CalcCoreModule> = () => import('@app/calc-core') as Promise<CalcCoreModule>,
): Promise<SelectedCore> {
  if (mode === 'fake') {
    const { createFakeCore } = await import('./fakeCore');
    return { core: createFakeCore(), kind: 'fake', note: FAKE_CORE_NOTE };
  }
  if (mode !== undefined && mode !== '' && mode !== 'real')
    throw new Error(`The calculation engine could not start: CALC_CORE="${mode}" is not a known setting (use "real", or "fake" for tests). No workbook was opened.`);
  try {
    const mod = await importReal();
    if (typeof mod.createCalcCore !== 'function') throw new Error('@app/calc-core does not export createCalcCore()');
    return { core: await mod.createCalcCore(), kind: 'real' };
  } catch (err) {
    const first = ((err as Error)?.message ?? String(err)).split('\n')[0];
    throw new Error(
      `The calculation engine could not be loaded (${first}). NextCell will not open workbooks without it, so no numbers are shown. Rebuild the app (pnpm build) or reinstall it.`,
    );
  }
}
