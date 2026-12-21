import { describe, expect, it } from 'vitest';
import { ConfirmQueue, type ConfirmInput } from '../../src/main/confirmQueue';
import type { ConfirmClosed, ConfirmRequest } from '@shared/ipc';

const ask = (ref: string): ConfirmInput => ({ kind: 'set-cell', sheet: 'Inputs', ref, current: { formatted: '1.08', empty: false }, input: '2' });

function queue(canAsk = true) {
  const added: ConfirmRequest[] = [];
  const closed: ConfirmClosed[] = [];
  const q = new ConfirmQueue({ added: (r) => added.push(r), closed: (c) => closed.push(c) }, () => canAsk);
  return { q, added, closed };
}

describe('ConfirmQueue', () => {
  it('keeps every request (a second does not replace the first) and answers each one once', async () => {
    const { q, added, closed } = queue();
    const a = q.request(ask('B2'));
    const b = q.request(ask('B3'));
    expect(added.map((r) => r.ref)).toEqual(['B2', 'B3']);
    expect(q.list().map((r) => r.ref)).toEqual(['B2', 'B3']);
    q.respond(added[0].id, true);
    q.respond(added[0].id, false); // late duplicate: ignored
    q.respond(added[1].id, false);
    await expect(a).resolves.toBe('allowed');
    await expect(b).resolves.toBe('denied');
    expect(closed).toEqual([
      { ids: [added[0].id], reason: 'allowed' },
      { ids: [added[1].id], reason: 'denied' },
    ]);
    expect(q.size).toBe(0);
  });

  it('cancelAll resolves every pending call (run stopped, workbook closed)', async () => {
    const { q, added, closed } = queue();
    const calls = [q.request(ask('B2')), q.request(ask('B3')), q.request(ask('B4'))];
    expect(q.cancelAll('run-stopped')).toBe(3);
    await expect(Promise.all(calls)).resolves.toEqual(['cancelled', 'cancelled', 'cancelled']);
    expect(closed).toEqual([{ ids: added.map((r) => r.id), reason: 'run-stopped' }]);
    expect(q.cancelAll('workbook-closed')).toBe(0);
    expect(closed).toHaveLength(1);
  });

  it('declines at once when there is no window to ask', async () => {
    const { q, added } = queue(false);
    await expect(q.request(ask('B2'))).resolves.toBe('cancelled');
    expect(added).toHaveLength(0);
  });
});
