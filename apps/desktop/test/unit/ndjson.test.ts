import { describe, expect, it } from 'vitest';
import { readFileSync, existsSync } from 'node:fs';
import { join } from 'node:path';
import { LineSplitter, StreamNormaliser } from '../../src/main/agent/ndjson';
import type { AgentEvent } from '@shared/ipc';

const FIX = join(import.meta.dirname, '../fixtures');

function parseAll(text: string): AgentEvent[] {
  const n = new StreamNormaliser();
  const s = new LineSplitter();
  // Feed in awkward chunks to exercise line splitting.
  const out: AgentEvent[] = [];
  for (let i = 0; i < text.length; i += 37) for (const l of s.push(text.slice(i, i + 37))) out.push(...n.parseLine(l));
  for (const l of s.flush()) out.push(...n.parseLine(l));
  return out;
}

describe('stream normaliser', () => {
  it('parses the recorded build stream', () => {
    const ev = parseAll(readFileSync(join(FIX, 'recorded-build.ndjson'), 'utf8'));
    expect(ev[0]).toMatchObject({ kind: 'session', sessionId: 'fake-session-0001' });
    const starts = ev.filter((e) => e.kind === 'tool-start');
    const ends = ev.filter((e) => e.kind === 'tool-end');
    expect(starts).toHaveLength(14);
    expect(ends).toHaveLength(14);
    expect(starts[0]).toMatchObject({ name: 'inspect_workbook' });
    expect(ends[0]).toMatchObject({ name: 'inspect_workbook', isError: false });
    const deltas = ev.filter((e) => e.kind === 'text-delta').map((e) => (e as { text: string }).text).join('');
    expect(deltas).toContain('Plan: KPI row');
    expect(ev.at(-1)).toMatchObject({ kind: 'result', isError: false, costUsd: 0.1234, permissionDenials: 0 });
  });

  it('tolerates garbage, unknown events and missing fields', () => {
    const n = new StreamNormaliser();
    expect(n.parseLine('not json')).toEqual([]);
    expect(n.parseLine('{"type":"brand_new_event","x":1}')).toEqual([]);
    expect(n.parseLine('{"type":"assistant"}')).toEqual([]);
    expect(n.parseLine('{"type":"user","message":{"content":"plain"}}')).toEqual([]);
    expect(n.parseLine('{"type":"result"}')).toMatchObject([{ kind: 'result', subtype: 'unknown', permissionDenials: 0 }]);
  });

  it('classifies rate limits, auth failures and budget stops', () => {
    const n = new StreamNormaliser();
    expect(n.parseLine(JSON.stringify({ type: 'rate_limit_event', rate_limit_info: { status: 'rejected', resetsAt: 1766200000 } }))).toMatchObject([
      { kind: 'rate-limit', status: 'rejected' },
      { kind: 'error', code: 'rate-limited' },
    ]);
    expect(n.parseLine(JSON.stringify({ type: 'rate_limit_event', rate_limit_info: { status: 'allowed' } }))).toHaveLength(1);
    expect(n.parseLine(JSON.stringify({ type: 'result', subtype: 'success', is_error: true, result: 'Invalid API key · Please run /login' }))[1]).toMatchObject({ kind: 'error', code: 'logged-out' });
    expect(n.parseLine(JSON.stringify({ type: 'result', subtype: 'error_max_budget_usd', is_error: true }))[1]).toMatchObject({ kind: 'error', code: 'budget' });
  });

  it('parses the live recording when present', () => {
    const p = join(FIX, 'recorded-live.ndjson');
    if (!existsSync(p)) return;
    const ev = parseAll(readFileSync(p, 'utf8'));
    expect(ev.some((e) => e.kind === 'session')).toBe(true);
    expect(ev.filter((e) => e.kind === 'tool-start').length).toBeGreaterThan(3);
    expect(ev.filter((e) => e.kind === 'tool-end').length).toBe(ev.filter((e) => e.kind === 'tool-start').length);
    expect(ev.some((e) => e.kind === 'result')).toBe(true);
  });
});
