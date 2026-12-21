/**
 * The native backend: spawns the user's own `claude` CLI headless, locked down
 * to the workbook MCP tools, and turns its NDJSON stream into AgentEvents.
 * One process per turn: after a `result` stdin is closed; the next message
 * resumes the stored session id with --resume. Model and effort are per run
 * (--model, --effort), so a change applies from the next message on.
 */
import { spawn, execFile, type ChildProcessWithoutNullStreams } from 'node:child_process';
import { appendFileSync, chmodSync, existsSync, unlinkSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import type { AgentConfigOption, AgentInfo } from '@shared/agents';
import type { AgentBackend, BackendSink, Preflight, TurnRequest } from './backend';
import { CLI_MISSING_MESSAGE, LineSplitter, LOGGED_OUT_MESSAGE, StreamNormaliser } from './ndjson';
import { WORKFLOW_PROMPT } from './prompt';
import { mergePath, quickPath } from './shellPath';

/**
 * Environment for the CLI. Besides --setting-sources '' and --restricted, these
 * keep CLAUDE.md files (user, project, parent folders) and auto-memory out of
 * the agent's context: it must act only on the app's prompt and tool results.
 */
export function agentEnv(base: NodeJS.ProcessEnv = process.env, path?: string): NodeJS.ProcessEnv {
  const env: NodeJS.ProcessEnv = { ...base, PATH: mergePath(path, base.PATH, quickPath()), CLAUDE_CODE_DISABLE_CLAUDE_MDS: '1', CLAUDE_CODE_DISABLE_AUTO_MEMORY: '1' };
  delete env.CLAUDECODE;
  delete env.CLAUDE_CODE_ENTRYPOINT;
  delete env.ELECTRON_RUN_AS_NODE;
  return env;
}

/**
 * The locked-down CLI arguments for one turn. Skills are delivered inside the
 * appended system prompt: loading them as a plugin needs the Skill tool and no
 * --disable-slash-commands, which would also expose the CLI's own built-in
 * skills (checked against claude 2.1.353), so the lockdown is kept instead.
 */
export function agentArgs(o: { configPath: string; budgetUsd?: number; model?: string; effort?: string; appendPrompt?: string; resume?: string }): string[] {
  const args = [
    '-p', '--input-format', 'stream-json', '--output-format', 'stream-json', '--verbose', '--include-partial-messages',
    '--tools', '', '--strict-mcp-config', '--mcp-config', o.configPath, '--setting-sources', '',
    '--disable-slash-commands', '--allowedTools', 'mcp__workbook__*', '--permission-mode', 'dontAsk',
    '--permission-prompts', 'none', '--restricted', '--append-system-prompt', o.appendPrompt ?? WORKFLOW_PROMPT,
    '--max-budget-usd', String(o.budgetUsd ?? 2),
  ];
  if (o.model) args.push('--model', o.model);
  if (o.effort) args.push('--effort', o.effort);
  if (o.resume) args.push('--resume', o.resume);
  return args;
}

const isJs = (bin: string) => /\.(m?js|cjs)$/.test(bin);

/** Build a spawn command; JS fake binaries run under Electron's own node. */
export function claudeCommand(bin: string, args: string[], path?: string): { file: string; args: string[]; env: NodeJS.ProcessEnv } {
  const env = agentEnv(process.env, path);
  if (isJs(bin)) return { file: process.execPath, args: [bin, ...args], env: { ...env, ELECTRON_RUN_AS_NODE: '1' } };
  return { file: bin, args, env };
}

export interface ClaudeModels {
  models: AgentConfigOption;
  efforts: AgentConfigOption;
  /** Effort levels each model accepts ([] = none). */
  effortsByModel: Record<string, string[]>;
  source: 'cli' | 'fallback';
}

const EFFORT_NAMES: Record<string, string> = { low: 'Low', medium: 'Medium', high: 'High', xhigh: 'Extra high', max: 'Max' };

export function fallbackModels(): ClaudeModels {
  const levels = ['low', 'medium', 'high', 'xhigh', 'max'];
  const models = [
    { value: 'default', name: 'Default' },
    { value: 'fable', name: 'Fable' },
    { value: 'opus', name: 'Opus' },
    { value: 'sonnet', name: 'Sonnet' },
    { value: 'haiku', name: 'Haiku' },
  ];
  return {
    models: { id: 'model', name: 'Model', category: 'model', options: models },
    efforts: { id: 'effort', name: 'Effort', category: 'thought_level', options: levels.map((l) => ({ value: l, name: EFFORT_NAMES[l] })) },
    effortsByModel: Object.fromEntries(models.map((m) => [m.value, levels])),
    source: 'fallback',
  };
}

/** Parse the CLI's `initialize` control response (models with their effort levels). */
export function parseModels(resp: unknown): ClaudeModels | null {
  const list = (resp as { models?: unknown })?.models;
  if (!Array.isArray(list) || !list.length) return null;
  const opts: AgentConfigOption['options'] = [];
  const byModel: Record<string, string[]> = {};
  const all = new Set<string>();
  for (const m of list as Record<string, unknown>[]) {
    if (typeof m?.value !== 'string') continue;
    if (m.overflow === true && m.value !== 'default') continue; // older models the CLI lists under "more"
    const name = typeof m.displayName === 'string' ? m.displayName : m.value;
    const resolved = typeof m.resolvedModel === 'string' && m.resolvedModel !== m.value ? m.resolvedModel : undefined;
    opts.push({ value: m.value, name, description: [typeof m.description === 'string' ? m.description : '', resolved].filter(Boolean).join(' · ') || undefined });
    const levels = m.supportsEffort === false || !Array.isArray(m.supportedEffortLevels) ? [] : (m.supportedEffortLevels as unknown[]).filter((x): x is string => typeof x === 'string');
    byModel[m.value] = levels;
    levels.forEach((l) => all.add(l));
  }
  if (!opts.length) return null;
  const order = ['low', 'medium', 'high', 'xhigh', 'max'];
  const levels = [...all].sort((a, b) => order.indexOf(a) - order.indexOf(b));
  return {
    models: { id: 'model', name: 'Model', category: 'model', options: opts },
    efforts: { id: 'effort', name: 'Effort', category: 'thought_level', options: levels.map((l) => ({ value: l, name: EFFORT_NAMES[l] ?? l })) },
    effortsByModel: byModel,
    source: 'cli',
  };
}

/**
 * Ask the installed CLI which models it offers (its stream-json `initialize`
 * control request; no prompt is sent, nothing is spent). Account details in
 * the response are ignored.
 */
export function probeClaudeModels(bin: string, path?: string, timeoutMs = 25_000): Promise<ClaudeModels | null> {
  return new Promise((resolve) => {
    const args = ['-p', '--input-format', 'stream-json', '--output-format', 'stream-json', '--verbose', '--tools', '', '--setting-sources', '', '--strict-mcp-config', '--disable-slash-commands', '--restricted'];
    const c = claudeCommand(bin, args, path);
    let child: ChildProcessWithoutNullStreams;
    try {
      child = spawn(c.file, c.args, { env: c.env, stdio: ['pipe', 'pipe', 'pipe'], cwd: process.env.TMPDIR || '/tmp' });
    } catch {
      resolve(null);
      return;
    }
    let done = false;
    const finish = (v: ClaudeModels | null) => {
      if (done) return;
      done = true;
      clearTimeout(timer);
      try {
        child.stdin.end();
        child.kill('SIGTERM');
      } catch {
        /* gone */
      }
      resolve(v);
    };
    const timer = setTimeout(() => finish(null), timeoutMs);
    const lines = new LineSplitter();
    child.stdout.setEncoding('utf8');
    child.stdout.on('data', (d: string) => {
      for (const l of lines.push(d)) {
        try {
          const o = JSON.parse(l) as { type?: string; response?: { subtype?: string; request_id?: string; response?: unknown } };
          if (o.type === 'control_response' && o.response?.request_id === 'nextcell-models') finish(parseModels(o.response.response));
        } catch {
          /* ignore */
        }
      }
    });
    child.on('error', () => finish(null));
    child.on('exit', () => finish(null));
    child.stdin.write(`${JSON.stringify({ type: 'control_request', request_id: 'nextcell-models', request: { subtype: 'initialize' } })}\n`);
  });
}

export interface ClaudeBackendOptions {
  info: AgentInfo;
  bin: () => string;
  budgetUsd?: number;
  /** Returns the --mcp-config JSON for this run. */
  mcpConfig: () => object;
  path?: () => string | undefined;
  models?: () => Promise<ClaudeModels>;
}

export class ClaudeCliBackend implements AgentBackend {
  private child: ChildProcessWithoutNullStreams | null = null;
  private configPath: string | null = null;

  constructor(private opts: ClaudeBackendOptions) {}

  get info(): AgentInfo {
    return this.opts.info;
  }

  private get bin(): string {
    return this.opts.bin();
  }

  /** Check the CLI exists and is signed in. Never reads credentials itself. */
  async preflight(): Promise<Preflight> {
    const run = (args: string[]) =>
      new Promise<{ code: number | null; stdout: string; err?: { code?: string | number | null; message: string } }>((resolve) => {
        const c = claudeCommand(this.bin, args, this.opts.path?.());
        execFile(c.file, c.args, { env: c.env, timeout: 20_000 }, (err, stdout) => {
          resolve({ code: err ? (typeof err.code === 'number' ? err.code : 1) : 0, stdout: String(stdout ?? ''), err: err ?? undefined });
        });
      });
    if (!isJs(this.bin) && this.bin.includes('/') && !existsSync(this.bin)) return { ok: false, code: 'cli-missing', message: CLI_MISSING_MESSAGE };
    const v = await run(['--version']);
    if (v.err && (v.err.code === 'ENOENT' || /ENOENT/.test(String(v.err.message)))) return { ok: false, code: 'cli-missing', message: CLI_MISSING_MESSAGE };
    if (v.code !== 0) return { ok: false, code: 'cli-missing', message: CLI_MISSING_MESSAGE };
    const a = await run(['auth', 'status']);
    try {
      const status = JSON.parse(a.stdout) as { loggedIn?: boolean };
      if (status.loggedIn === false) return { ok: false, code: 'logged-out', message: LOGGED_OUT_MESSAGE };
    } catch {
      // Unknown output: don't block; the run itself will report auth errors.
      if (a.code !== 0 && /log ?in|not authenticated/i.test(a.stdout)) return { ok: false, code: 'logged-out', message: LOGGED_OUT_MESSAGE };
    }
    return { ok: true };
  }

  running(): boolean {
    return this.child !== null;
  }

  async options(): Promise<AgentConfigOption[]> {
    const m = (await this.opts.models?.()) ?? fallbackModels();
    return [m.models, m.efforts];
  }

  async start(req: TurnRequest, sink: BackendSink): Promise<void> {
    this.configPath = join(req.workDir, 'mcp-config.json');
    writeFileSync(this.configPath, JSON.stringify(this.opts.mcpConfig()), { mode: 0o600 });
    chmodSync(this.configPath, 0o600);
    // Effort only where the chosen model accepts it (the CLI lists levels per model).
    let effort = req.settings.effort;
    const model = process.env.AGENT_MODEL || req.settings.model;
    if (effort && this.opts.models) {
      const m = await this.opts.models();
      const levels = m.effortsByModel[model ?? 'default'];
      if (levels && !levels.includes(effort)) effort = undefined;
    }
    const args = agentArgs({
      configPath: this.configPath,
      budgetUsd: this.opts.budgetUsd,
      model: model && model !== 'default' ? model : undefined,
      effort,
      appendPrompt: req.systemPrompt,
      resume: req.resumeSessionId,
    });
    const c = claudeCommand(this.bin, args, this.opts.path?.());
    const normaliser = new StreamNormaliser();
    const lines = new LineSplitter();
    let stderrTail = '';
    let sawResult = false;
    let sawError = false;
    let child: ChildProcessWithoutNullStreams;
    try {
      child = spawn(c.file, c.args, { cwd: req.workDir, env: c.env, stdio: ['pipe', 'pipe', 'pipe'] });
    } catch (err) {
      sink.event({ kind: 'error', code: 'cli-missing', message: `${CLI_MISSING_MESSAGE} (${(err as Error).message})` });
      sink.ended(null);
      return;
    }
    this.child = child;
    const forward = (line: string) => {
      for (const e of normaliser.parseLine(line)) {
        if (e.kind === 'result') {
          sawResult = true;
          sink.event(e);
          // One turn per process: close stdin so the CLI exits cleanly.
          if (this.child === child) child.stdin.end();
          continue;
        }
        if (e.kind === 'error') sawError = true;
        sink.event(e);
      }
    };
    child.stdout.setEncoding('utf8');
    const rawLog = process.env.AGENT_RAW_LOG;
    child.stdout.on('data', (d: string) => {
      if (rawLog) appendFileSync(rawLog, d);
      lines.push(d).forEach(forward);
    });
    child.stderr.setEncoding('utf8');
    child.stderr.on('data', (d: string) => {
      stderrTail = (stderrTail + d).slice(-4000);
    });
    child.on('error', (err) => {
      if (this.child !== child) return;
      this.child = null;
      this.cleanupConfig();
      sink.event({ kind: 'error', code: 'cli-missing', message: `${CLI_MISSING_MESSAGE} (${err.message})` });
      sink.ended(null);
    });
    child.on('exit', (code) => {
      lines.flush().forEach(forward);
      if (this.child !== child) return;
      this.child = null;
      this.cleanupConfig();
      if (!sawResult && !sawError) {
        const tail = stderrTail.trim();
        if (/not logged in|login|authenticat|api key/i.test(tail)) sink.event({ kind: 'error', code: 'logged-out', message: LOGGED_OUT_MESSAGE });
        else if (/rate.?limit|usage limit/i.test(tail)) sink.event({ kind: 'error', code: 'rate-limited', message: 'You have hit your Claude usage limit. Try again later.' });
        else if (code !== 0) sink.event({ kind: 'error', code: 'crashed', message: `Claude Code exited unexpectedly (code ${code}). ${tail.split('\n').slice(-3).join(' ')}`.trim() });
      }
      sink.ended(code);
    });
    this.send(req.prompt);
  }

  send(text: string): void {
    const msg = { type: 'user', message: { role: 'user', content: text } };
    this.child?.stdin.write(`${JSON.stringify(msg)}\n`);
  }

  stop(): void {
    const c = this.child;
    this.child = null;
    if (c) {
      c.stdin.end();
      c.kill('SIGTERM');
      this.cleanupConfig();
    }
  }

  dispose(): void {
    this.stop();
  }

  private cleanupConfig(): void {
    if (this.configPath && existsSync(this.configPath)) {
      try {
        unlinkSync(this.configPath);
      } catch {
        /* ignore */
      }
    }
    this.configPath = null;
  }
}
