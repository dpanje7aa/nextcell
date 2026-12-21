/**
 * GUI apps on macOS start with a minimal PATH (/usr/bin:/bin:/usr/sbin:/sbin).
 * Agents installed by Homebrew, npm/pnpm/bun or their own installers live
 * elsewhere, so the PATH the user's login shell builds is resolved once (with
 * a timeout) and merged with the common install locations.
 */
import { execFile } from 'node:child_process';
import { existsSync } from 'node:fs';
import { homedir } from 'node:os';
import { delimiter, join } from 'node:path';

export function commonBinDirs(home = homedir()): string[] {
  return [
    join(home, '.local/bin'),
    join(home, '.claude/local'),
    '/opt/homebrew/bin',
    '/usr/local/bin',
    join(home, '.npm-global/bin'),
    join(home, '.npm/bin'),
    join(home, 'Library/pnpm'),
    join(home, '.local/share/pnpm'),
    join(home, '.bun/bin'),
    join(home, '.volta/bin'),
    join(home, '.cargo/bin'),
    join(home, 'go/bin'),
    join(home, '.opencode/bin'),
    join(home, '.deno/bin'),
  ];
}

const MARK = '__NEXTCELL_PATH__';

/** Ask the login shell for its PATH. Resolves '' on any failure (never throws, never hangs past timeoutMs). */
export function loginShellPath(timeoutMs = 4000): Promise<string> {
  const shell = process.env.SHELL && existsSync(process.env.SHELL) ? process.env.SHELL : '/bin/zsh';
  return new Promise((resolve) => {
    try {
      execFile(shell, ['-ilc', `printf '${MARK}%s${MARK}' "$PATH"`], { timeout: timeoutMs, env: { ...process.env, TERM: 'dumb' } }, (_err, stdout) => {
        const m = new RegExp(`${MARK}(.*?)${MARK}`, 's').exec(String(stdout ?? ''));
        resolve(m ? m[1].trim() : '');
      });
    } catch {
      resolve('');
    }
  });
}

/** Merge PATH lists, keeping the first occurrence of each directory. */
export function mergePath(...parts: (string | string[] | undefined)[]): string {
  const seen = new Set<string>();
  const out: string[] = [];
  for (const p of parts) {
    const list = Array.isArray(p) ? p : (p ?? '').split(delimiter);
    for (const d of list) {
      if (!d || seen.has(d)) continue;
      seen.add(d);
      out.push(d);
    }
  }
  return out.join(delimiter);
}

let cached: Promise<string> | null = null;

/** The PATH used to find and run agents: login shell PATH, process PATH, then common locations. */
export function resolvedPath(opts: { refresh?: boolean } = {}): Promise<string> {
  if (!cached || opts.refresh) cached = loginShellPath().then((shellPath) => mergePath(shellPath, process.env.PATH, commonBinDirs()));
  return cached;
}

/** Synchronous best effort (before the shell answered): process PATH plus common locations. */
export function quickPath(): string {
  return mergePath(process.env.PATH, commonBinDirs());
}
