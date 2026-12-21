/**
 * Load-time parity reports, kept across app restarts so reopening an unchanged file does not
 * verify it again (minutes on a large model). One file per report under <dataDir>/parity-cache,
 * named by a hash of the key and the cache version; the version names the app and the IronCalc
 * build, so an upgrade (which can change computed values) never reuses an old report.
 *
 * Bounded: the newest MAX_ENTRIES files and MAX_TOTAL_BYTES in all; a report whose JSON is over
 * MAX_ENTRY_BYTES is not stored (it is recomputed next time). Anything unreadable counts as a miss.
 */
import { createHash } from 'node:crypto';
import { mkdirSync, readdirSync, readFileSync, renameSync, statSync, unlinkSync, utimesSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import type { ParityReport } from '@contract';

export interface ParityCacheLimits {
  maxEntries?: number;
  maxEntryBytes?: number;
  maxTotalBytes?: number;
}

interface Stored {
  version: string;
  key: string;
  report: ParityReport;
}

export class ParityCache {
  private memory = new Map<string, ParityReport>();
  private dir: string;
  private maxEntries: number;
  private maxEntryBytes: number;
  private maxTotalBytes: number;

  constructor(
    dataDir: string,
    private version: string,
    limits: ParityCacheLimits = {},
  ) {
    this.dir = join(dataDir, 'parity-cache');
    this.maxEntries = limits.maxEntries ?? 50;
    this.maxEntryBytes = limits.maxEntryBytes ?? 4 * 1048576;
    this.maxTotalBytes = limits.maxTotalBytes ?? 32 * 1048576;
  }

  private file(key: string): string {
    return join(this.dir, `${createHash('sha256').update(`${this.version}\n${key}`).digest('hex').slice(0, 40)}.json`);
  }

  get(key: string): ParityReport | undefined {
    const hit = this.memory.get(key);
    if (hit) return hit;
    const f = this.file(key);
    try {
      const stored = JSON.parse(readFileSync(f, 'utf8')) as Stored;
      if (stored.version !== this.version || stored.key !== key || !stored.report || typeof stored.report.totalFormulaCells !== 'number' || !Array.isArray(stored.report.issues)) return undefined;
      this.memory.set(key, stored.report);
      // Recently used files survive pruning.
      const now = new Date();
      utimesSync(f, now, now);
      return stored.report;
    } catch {
      return undefined;
    }
  }

  set(key: string, report: ParityReport): void {
    this.memory.set(key, report);
    try {
      const json = JSON.stringify({ version: this.version, key, report } satisfies Stored);
      if (Buffer.byteLength(json) > this.maxEntryBytes) return;
      mkdirSync(this.dir, { recursive: true });
      const f = this.file(key);
      writeFileSync(`${f}.tmp`, json);
      renameSync(`${f}.tmp`, f);
      this.prune();
    } catch (err) {
      // A cache that cannot be written only costs a recomputation next time.
      console.warn(`[parity-cache] not saved: ${(err as Error).message}`);
    }
  }

  private prune(): void {
    const files = readdirSync(this.dir)
      .filter((n) => n.endsWith('.json'))
      .map((n) => {
        try {
          const st = statSync(join(this.dir, n));
          return { n, t: st.mtimeMs, size: st.size };
        } catch {
          return null;
        }
      })
      .filter((x): x is { n: string; t: number; size: number } => !!x)
      .sort((a, b) => b.t - a.t);
    let total = 0;
    files.forEach((f, i) => {
      total += f.size;
      if (i < this.maxEntries && total <= this.maxTotalBytes) return;
      try {
        unlinkSync(join(this.dir, f.n));
      } catch {
        /* already gone */
      }
    });
  }
}
