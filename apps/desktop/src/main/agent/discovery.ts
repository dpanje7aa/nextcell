/**
 * Finds the agents available on this Mac: the native Claude Code CLI, known
 * ACP-capable CLIs on the login-shell PATH (with version and how each is
 * started in ACP mode), agents listed in the official ACP registry (shown as
 * "available to install", never installed by the app) and user-defined ones.
 */
import { execFile } from 'node:child_process';
import { accessSync, constants, existsSync, readFileSync, realpathSync, statSync, writeFileSync } from 'node:fs';
import { delimiter, isAbsolute, join } from 'node:path';
import type { AgentInfo, RegistryAgent } from '@shared/agents';
import { KNOWN_AGENTS, NATIVE_CLAUDE_ID, type KnownAgent } from './knownAgents';

export const REGISTRY_URL = 'https://cdn.agentclientprotocol.com/registry/v1/latest/registry.json';

/** First executable named `bin` on the PATH list, or null. Absolute paths are checked as given. */
export function which(bin: string, path: string): string | null {
  const candidates = isAbsolute(bin) ? [bin] : path.split(delimiter).filter(Boolean).map((d) => join(d, bin));
  for (const c of candidates) {
    try {
      if (!statSync(c).isFile()) continue;
      accessSync(c, constants.X_OK);
      return c;
    } catch {
      /* next */
    }
  }
  return null;
}

export interface RunResult {
  code: number | null;
  stdout: string;
  stderr: string;
  error?: string;
}

/** Run a program briefly (version / help probes). JS files run under Electron's node. */
export function runQuick(file: string, args: string[], env: NodeJS.ProcessEnv, timeoutMs = 8000): Promise<RunResult> {
  const js = /\.(m?js|cjs)$/.test(file);
  const cmd = js ? process.execPath : file;
  const argv = js ? [file, ...args] : args;
  const e = js ? { ...env, ELECTRON_RUN_AS_NODE: '1' } : env;
  return new Promise((resolve) => {
    try {
      execFile(cmd, argv, { env: e, timeout: timeoutMs, maxBuffer: 2 * 1024 * 1024 }, (err, stdout, stderr) => {
        resolve({
          code: err ? (typeof (err as { code?: unknown }).code === 'number' ? ((err as { code: number }).code) : 1) : 0,
          stdout: String(stdout ?? ''),
          stderr: String(stderr ?? ''),
          error: err ? err.message : undefined,
        });
      });
    } catch (err) {
      resolve({ code: 1, stdout: '', stderr: '', error: (err as Error).message });
    }
  });
}

export function parseVersion(text: string): string | undefined {
  const m = /(\d+\.\d+(?:\.\d+)?(?:[-+][\w.]+)?)/.exec(text);
  return m?.[1];
}

export interface DiscoveryOptions {
  path: string;
  env?: NodeJS.ProcessEnv;
  /** Path of the native `claude` (CLAUDE_BIN or found on PATH). */
  claudeBin?: string;
  known?: KnownAgent[];
  /** Skip `--help` probes (faster; status becomes 'unknown' where it matters). */
  skipHelp?: boolean;
}

/** One known agent on this machine, or null when neither it nor its base program is installed. */
async function probeKnown(k: KnownAgent, opts: DiscoveryOptions): Promise<AgentInfo | null> {
  const env = { ...(opts.env ?? process.env), PATH: opts.path };
  const base: Omit<AgentInfo, 'status'> = {
    id: k.id,
    name: k.name,
    backend: 'acp',
    source: 'path',
    args: k.acpArgs,
    installHint: k.installHint,
    loginHint: k.loginHint,
    dataGoesTo: k.dataGoesTo,
    lockedDown: false,
  };
  for (const bin of k.bins) {
    const p = which(bin, opts.path);
    if (!p) continue;
    const v = await runQuick(p, ['--version'], env, 6000);
    const version = parseVersion(`${v.stdout}\n${v.stderr}`);
    let status: AgentInfo['status'] = 'ready';
    let statusDetail: string | undefined;
    if (k.acpHelpMarker && !opts.skipHelp) {
      const h = await runQuick(p, ['--help'], env, 8000);
      const text = `${h.stdout}\n${h.stderr}`;
      if (!text.trim()) {
        status = 'unknown';
        statusDetail = 'Could not read its --help output; use Test connection.';
      } else if (!text.includes(k.acpHelpMarker)) {
        status = 'acp-unsupported';
        statusDetail = `This version's --help does not mention "${k.acpHelpMarker}". Update it (${k.installHint}).`;
      }
    } else if (!k.acpHelpMarker) {
      statusDetail = 'ACP mode not checked offline; use Test connection.';
    }
    return { ...base, status, statusDetail, path: p, version, command: p };
  }
  for (const bin of k.baseBins ?? []) {
    const p = which(bin, opts.path);
    if (!p) continue;
    const v = await runQuick(p, ['--version'], env, 6000);
    return {
      ...base,
      id: k.id,
      status: 'acp-unsupported',
      statusDetail: k.adapterHint ?? `${bin} was found but its ACP program is not installed.`,
      path: p,
      version: parseVersion(`${v.stdout}\n${v.stderr}`),
    };
  }
  return null;
}

/** The native Claude Code CLI (the default, locked-down backend). */
export async function probeClaude(opts: DiscoveryOptions): Promise<AgentInfo> {
  const env = { ...(opts.env ?? process.env), PATH: opts.path };
  const bin = opts.claudeBin && (opts.claudeBin.includes('/') || /\.(m?js|cjs)$/.test(opts.claudeBin)) ? opts.claudeBin : which(opts.claudeBin || 'claude', opts.path);
  const info: AgentInfo = {
    id: NATIVE_CLAUDE_ID,
    name: 'Claude Code',
    backend: 'claude-cli',
    source: 'builtin',
    status: 'not-installed',
    installHint: 'Install Claude Code from claude.com/claude-code',
    loginHint: 'claude, then /login',
    dataGoesTo: 'Anthropic (through your own Claude Code login)',
    lockedDown: true,
  };
  if (!bin || (!/\.(m?js|cjs)$/.test(bin) && !existsSync(bin))) return { ...info, statusDetail: 'claude was not found on your PATH.' };
  const v = await runQuick(bin, ['--version'], env, 10_000);
  if (v.code !== 0) return { ...info, path: bin, statusDetail: `claude --version failed: ${(v.stderr || v.error || '').slice(0, 200)}` };
  const a = await runQuick(bin, ['auth', 'status'], env, 15_000);
  let status: AgentInfo['status'] = 'ready';
  try {
    if ((JSON.parse(a.stdout) as { loggedIn?: boolean }).loggedIn === false) status = 'not-logged-in';
  } catch {
    if (a.code !== 0 && /log ?in|not authenticated/i.test(a.stdout + a.stderr)) status = 'not-logged-in';
  }
  return {
    ...info,
    status,
    statusDetail: status === 'not-logged-in' ? 'Claude Code is installed but not signed in.' : 'Runs headless with only the workbook tools.',
    path: bin,
    command: bin,
    version: parseVersion(v.stdout),
  };
}

export async function discoverLocal(opts: DiscoveryOptions): Promise<AgentInfo[]> {
  const known = opts.known ?? KNOWN_AGENTS;
  const [claude, ...rest] = await Promise.all([probeClaude(opts), ...known.map((k) => probeKnown(k, opts).catch(() => null))]);
  return [claude, ...rest.filter((a): a is AgentInfo => a !== null)];
}

// ---------- registry ----------

interface RegistryEntry {
  id: string;
  name: string;
  version: string;
  description?: string;
  website?: string;
  repository?: string;
  distribution?: {
    npx?: { package: string; args?: string[] };
    uvx?: { package: string; args?: string[] };
    binary?: Record<string, { cmd: string; args?: string[] }>;
  };
}

export function registryCommand(e: RegistryEntry): string {
  const d = e.distribution ?? {};
  if (d.npx) return ['npx', d.npx.package, ...(d.npx.args ?? [])].join(' ');
  if (d.uvx) return ['uvx', d.uvx.package, ...(d.uvx.args ?? [])].join(' ');
  if (d.binary) {
    const plat = `${process.platform === 'darwin' ? 'darwin' : process.platform}-${process.arch === 'arm64' ? 'aarch64' : 'x86_64'}`;
    const b = d.binary[plat] ?? Object.values(d.binary)[0];
    if (b) return `download from the agent's site, then run: ${[b.cmd.replace(/^\.\/(.*\/)?/, ''), ...(b.args ?? [])].join(' ')}`;
  }
  return 'see the agent website';
}

export function parseRegistry(json: unknown, detectedIds: Set<string>): RegistryAgent[] {
  const agents = (json as { agents?: RegistryEntry[] })?.agents;
  if (!Array.isArray(agents)) return [];
  return agents
    .filter((a) => a && typeof a.id === 'string' && typeof a.name === 'string')
    .map((a) => ({
      id: a.id,
      name: a.name,
      version: String(a.version ?? ''),
      description: String(a.description ?? '').slice(0, 200),
      command: registryCommand(a),
      website: a.website ?? a.repository,
      detected: detectedIds.has(a.id),
    }));
}

/**
 * The registry, from the network (cached in userData), else the cache, else
 * the snapshot bundled with the app. Never installs anything.
 */
export async function loadRegistry(opts: { cacheFile: string; snapshotFile: string; offline?: boolean; timeoutMs?: number }): Promise<{ json: unknown; source: 'network' | 'cache' | 'bundled' | 'none'; fetchedAt?: number }> {
  if (!opts.offline) {
    try {
      const ctl = new AbortController();
      const t = setTimeout(() => ctl.abort(), opts.timeoutMs ?? 5000);
      const res = await fetch(REGISTRY_URL, { signal: ctl.signal, headers: { accept: 'application/json' } });
      clearTimeout(t);
      if (res.ok) {
        const json = (await res.json()) as unknown;
        if (Array.isArray((json as { agents?: unknown }).agents)) {
          try {
            writeFileSync(opts.cacheFile, JSON.stringify({ fetchedAt: Date.now(), json }));
          } catch {
            /* cache is optional */
          }
          return { json, source: 'network', fetchedAt: Date.now() };
        }
      }
    } catch {
      /* offline: fall through */
    }
  }
  try {
    const c = JSON.parse(readFileSync(opts.cacheFile, 'utf8')) as { fetchedAt: number; json: unknown };
    return { json: c.json, source: 'cache', fetchedAt: c.fetchedAt };
  } catch {
    /* none */
  }
  try {
    return { json: JSON.parse(readFileSync(opts.snapshotFile, 'utf8')), source: 'bundled' };
  } catch {
    return { json: null, source: 'none' };
  }
}

/** Resolve a custom agent's command on the PATH (absolute paths as given). */
export function resolveCommand(command: string, path: string): string | null {
  if (command.includes('/')) {
    try {
      return realpathSync(command) ? command : null;
    } catch {
      return null;
    }
  }
  return which(command, path);
}
