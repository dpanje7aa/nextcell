import { useEffect, useState } from 'react';
import type { CellData, ResolvedBinding } from '@shared/ipc';
import { useStore } from '../store';

export interface RangeData {
  binding: ResolvedBinding | null;
  cells: CellData[][] | null;
  error: string | null;
}

/** Resolve a binding and fetch its cells; refetches whenever cells change. */
export function useRange(ref: string | null | undefined): RangeData {
  const revision = useStore((s) => s.revision);
  const wbId = useStore((s) => s.workbook?.id);
  const [data, setData] = useState<RangeData>({ binding: null, cells: null, error: null });
  useEffect(() => {
    let alive = true;
    if (!ref || !wbId) {
      setData({ binding: null, cells: null, error: null });
      return;
    }
    (async () => {
      const b = await window.api.resolve(ref);
      if (!b) {
        if (alive) setData({ binding: null, cells: null, error: `Cannot resolve "${ref}"` });
        return;
      }
      try {
        const cells = await window.api.getCells(b.sheet, b.range);
        if (alive) setData({ binding: b, cells, error: null });
      } catch (e) {
        if (alive) setData({ binding: b, cells: null, error: (e as Error).message });
      }
    })();
    return () => {
      alive = false;
    };
  }, [ref, revision, wbId]);
  return data;
}

/** Multiple refs (input panels). */
export function useRanges(refs: string[]): RangeData[] {
  const revision = useStore((s) => s.revision);
  const wbId = useStore((s) => s.workbook?.id);
  const key = refs.join('\u0001');
  const [data, setData] = useState<RangeData[]>([]);
  useEffect(() => {
    let alive = true;
    (async () => {
      const out: RangeData[] = [];
      for (const ref of refs) {
        const b = await window.api.resolve(ref);
        if (!b) {
          out.push({ binding: null, cells: null, error: `Cannot resolve "${ref}"` });
          continue;
        }
        out.push({ binding: b, cells: await window.api.getCells(b.sheet, b.range), error: null });
      }
      if (alive) setData(out);
    })();
    return () => {
      alive = false;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [key, revision, wbId]);
  return data;
}

/** Resolve a binding only (sheet views fetch their own cells per visible window). Re-resolves after edits: a sheet's used range can grow. */
export function useBinding(ref: string | null | undefined): { binding: ResolvedBinding | null; error: string | null } {
  const revision = useStore((s) => s.revision);
  const wbId = useStore((s) => s.workbook?.id);
  const [data, setData] = useState<{ binding: ResolvedBinding | null; error: string | null }>({ binding: null, error: null });
  useEffect(() => {
    let alive = true;
    if (!ref || !wbId) {
      setData({ binding: null, error: null });
      return;
    }
    void window.api.resolve(ref).then((b) => {
      if (!alive) return;
      setData((cur) => (b ? (cur.binding?.sheet === b.sheet && cur.binding.range === b.range ? cur : { binding: b, error: null }) : { binding: null, error: `Cannot resolve "${ref}"` }));
    });
    return () => {
      alive = false;
    };
  }, [ref, revision, wbId]);
  return data;
}
