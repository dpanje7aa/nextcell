/** The calc core is never silently replaced by the fake: only CALC_CORE=fake selects it. */
import { describe, expect, it, vi } from 'vitest';

const fakeLoads = vi.hoisted(() => ({ n: 0 }));
vi.mock('../../src/main/core/fakeCore', async (importOriginal) => {
  fakeLoads.n++;
  return importOriginal();
});

import { FAKE_CORE_NOTE, selectCore } from '../../src/main/core/select';

const broken = () => Promise.reject(new Error('Cannot find module @ironcalc/nodejs-darwin-arm64'));

describe('selectCore', () => {
  it('a normal launch loads the real core and never imports the fake', async () => {
    const s = await selectCore(undefined);
    expect(s.kind).toBe('real');
    expect(s.note).toBeUndefined();
    expect(fakeLoads.n).toBe(0);
  });

  it('a failed real-core import is an error, not a fallback (unset and "real")', async () => {
    await expect(selectCore(undefined, broken)).rejects.toThrow(/calculation engine could not be loaded \(Cannot find module .*\)\. NextCell will not open workbooks/);
    await expect(selectCore('real', broken)).rejects.toThrow(/could not be loaded/);
    await expect(selectCore('', broken)).rejects.toThrow(/could not be loaded/);
    await expect(selectCore(undefined, async () => ({}))).rejects.toThrow(/does not export createCalcCore/);
    expect(fakeLoads.n).toBe(0);
  });

  it('an unknown CALC_CORE value is an error', async () => {
    await expect(selectCore('fallback')).rejects.toThrow(/CALC_CORE="fallback" is not a known setting/);
    expect(fakeLoads.n).toBe(0);
  });

  it('CALC_CORE=fake is the only way to the fake core, and it says TEST DATA', async () => {
    const s = await selectCore('fake', broken);
    expect(s.kind).toBe('fake');
    expect(s.note).toBe(FAKE_CORE_NOTE);
    expect(s.note).toMatch(/^TEST DATA/);
    expect(fakeLoads.n).toBe(1);
  });
});
