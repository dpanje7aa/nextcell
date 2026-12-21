/**
 * Coalesce rapid edits of one cell (a slider drag): at most one edit per cell
 * is in flight; while it runs, newer values replace the queued one, and when
 * it finishes the newest queued value is sent. So the engine never queues a
 * backlog of stale positions, and the last value the user chose always lands
 * last.
 */
export type SendEdit = (sheet: string, ref: string, value: string) => Promise<unknown>;

export function createLatestWins(send: SendEdit) {
  const cells = new Map<string, { next: string | null; drained: Promise<void> }>();
  return function setLatest(sheet: string, ref: string, value: string): Promise<void> {
    const key = `${sheet}!${ref}`;
    const cur = cells.get(key);
    if (cur) {
      cur.next = value;
      return cur.drained;
    }
    const st: { next: string | null; drained: Promise<void> } = { next: value, drained: Promise.resolve() };
    cells.set(key, st);
    st.drained = (async () => {
      try {
        while (st.next !== null) {
          const v = st.next;
          st.next = null;
          try {
            await send(sheet, ref, v);
          } catch {
            /* a failed intermediate value is superseded by the next one; the cell shows what the engine holds */
          }
        }
      } finally {
        cells.delete(key);
      }
    })();
    return st.drained;
  };
}
