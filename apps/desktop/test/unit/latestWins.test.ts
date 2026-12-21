import { describe, expect, it } from 'vitest';
import { createLatestWins } from '../../src/renderer/src/lib/latestWins';

describe('createLatestWins (slider drags)', () => {
  it('sends at most one edit per cell at a time and always sends the newest value last', async () => {
    const sent: string[] = [];
    let inFlight = 0;
    let maxInFlight = 0;
    const set = createLatestWins(async (_s, _r, v) => {
      inFlight++;
      maxInFlight = Math.max(maxInFlight, inFlight);
      sent.push(v);
      await new Promise((r) => setTimeout(r, 20));
      inFlight--;
    });
    const done = [];
    for (let i = 1; i <= 30; i++) done.push(set('Inputs', 'B2', String(i)));
    await Promise.all(done);
    expect(maxInFlight).toBe(1);
    expect(sent).toEqual(['1', '30']);
    // A later drag on the same cell starts a new chain.
    await set('Inputs', 'B2', '31');
    expect(sent.at(-1)).toBe('31');
  });

  it('a failed edit does not stop the newest value from being sent', async () => {
    const sent: string[] = [];
    const set = createLatestWins(async (_s, _r, v) => {
      sent.push(v);
      await new Promise((r) => setTimeout(r, 5));
      if (v === '1') throw new Error('engine busy');
    });
    const a = set('Inputs', 'B2', '1');
    const b = set('Inputs', 'B2', '2');
    await Promise.all([a, b]);
    expect(sent).toEqual(['1', '2']);
  });

  it('cells are independent', async () => {
    const sent: string[] = [];
    const set = createLatestWins(async (s, r, v) => {
      sent.push(`${r}=${v}`);
    });
    await Promise.all([set('S', 'A1', '1'), set('S', 'A2', '2')]);
    expect(sent.sort()).toEqual(['A1=1', 'A2=2']);
  });
});
