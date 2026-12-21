/**
 * Generic ACP client backend: starts an Agent Client Protocol agent over
 * stdio, gives it the app's workbook MCP server, and maps `session/update`
 * notifications to the app's AgentEvents.
 *
 * What the protocol lets the app restrict, it does:
 * - no filesystem and no terminal client capabilities (fs/* and terminal/*
 *   requests are refused);
 * - the agent's working folder is an empty per-workbook folder;
 * - a minimal environment (PATH, HOME, locale, temp dir, plus env values the
 *   user stored for a custom agent);
 * - every permission request goes to the app's dialog, deny by default.
 * What it cannot: an ACP agent's own built-in tools (shell, files, web) run
 * inside the agent and are not removed by any of the above.
 */
import { spawn, type ChildProcessWithoutNullStreams } from 'node:child_process';
import { mkdirSync } from 'node:fs';
import { join } from 'node:path';
import type { AgentConfigOption, AgentInfo, AgentTestResult } from '@shared/agents';
import type { AgentEvent } from '@shared/ipc';
import type {
  InitializeResponse,
  NewSessionResponse,
  PromptResponse,
  RequestPermissionRequest,
  RequestPermissionResponse,
  SessionConfigOption,
  SessionNotification,
} from '@agentclientprotocol/sdk';
import { ACP_PROTOCOL_VERSION, AcpClient, AcpError, methodNotFound } from './acpClient';
import type { AgentBackend, BackendSink, Preflight, TurnRequest } from './backend';
import { summarise } from './ndjson';
import { workbookToolName, type PermissionBroker } from './permissions';

export interface AcpLaunch {
  command: string;
  args: string[];
  /** Extra env (custom agents' stored values). */
  env: Record<string, string>;
  path: string;
}

export interface AcpBackendDeps {
  mcp: () => { url: string; token: string };
  /** Script that bridges stdio MCP to the app's HTTP endpoint (agents without HTTP MCP support). */
  bridgeScript: string;
  permissions: PermissionBroker;
  /** The agent advertised model / effort options. */
  onOptions?: (opts: AgentConfigOption[]) => void;
  appVersion?: string;
}

/** Only these reach the agent; secrets in the app's own environment do not. */
const PASS_ENV = ['HOME', 'USER', 'LOGNAME', 'SHELL', 'TMPDIR', 'LANG', 'LC_ALL', 'LC_CTYPE', 'XDG_CONFIG_HOME', 'XDG_DATA_HOME', 'XDG_CACHE_HOME', 'XDG_STATE_HOME', '__CF_USER_TEXT_ENCODING'];

export function minimalEnv(path: string, extra: Record<string, string> = {}, base: NodeJS.ProcessEnv = process.env): NodeJS.ProcessEnv {
  const env: NodeJS.ProcessEnv = { PATH: path, TERM: 'dumb', NO_COLOR: '1' };
  for (const k of PASS_ENV) if (base[k] !== undefined) env[k] = base[k];
  return { ...env, ...extra };
}

/** Model and effort controls an agent advertised (other config options, e.g. permission modes, are not offered). */
export function pickConfigOptions(list: SessionConfigOption[] | null | undefined): AgentConfigOption[] {
  const out: AgentConfigOption[] = [];
  for (const o of list ?? []) {
    if (!o || (o as { type?: string }).type !== 'select') continue;
    const cat = o.category === 'model' ? 'model' : o.category === 'thought_level' ? 'thought_level' : null;
    if (!cat) continue;
    const sel = o as SessionConfigOption & { currentValue: string; options: unknown[] };
    const flat: AgentConfigOption['options'] = [];
    for (const x of sel.options ?? []) {
      const g = x as { group?: string; options?: { value: string; name: string; description?: string | null }[]; value?: string; name?: string; description?: string | null };
      if (Array.isArray(g.options)) for (const y of g.options) flat.push({ value: y.value, name: y.name, description: y.description ?? undefined });
      else if (typeof g.value === 'string') flat.push({ value: g.value, name: g.name ?? g.value, description: g.description ?? undefined });
    }
    out.push({ id: o.id, name: o.name, category: cat, currentValue: String(sel.currentValue ?? ''), options: flat });
  }
  return out;
}

function stderrTail(prev: string, d: string): string {
  return (prev + d).slice(-4000);
}

export class AcpBackend implements AgentBackend {
  private child: ChildProcessWithoutNullStreams | null = null;
  private client: AcpClient | null = null;
  private init: InitializeResponse | null = null;
  private sessionId: string | null = null;
  private config: SessionConfigOption[] = [];
  /** The instructions this session already has (system prompt or first-turn preamble). */
  private sentInstructions: string | null = null;
  private turn: { sink: BackendSink; cancelled: boolean; denials: number; cost?: number; currency?: string } | null = null;
  private queued: string[] = [];
  private stderr = '';
  private alwaysWorkbook = false;
  private loading = false;
  /** A session/prompt is waiting for its answer. */
  private inflight = false;
  private seg = { id: '', text: '', n: 0, tools: new Map<string, { name: string; input: unknown }>() };

  constructor(
    public readonly info: AgentInfo,
    private launch: AcpLaunch,
    private deps: AcpBackendDeps,
  ) {}

  running(): boolean {
    return this.turn !== null;
  }

  async preflight(): Promise<Preflight> {
    if (!this.launch.command) return { ok: false, code: 'cli-missing', message: `${this.info.name} has no command configured.` };
    if (this.info.status === 'not-installed') return { ok: false, code: 'cli-missing', message: `${this.info.name} is not installed on this Mac. ${this.info.installHint ?? ''}`.trim() };
    if (this.info.status === 'acp-unsupported') return { ok: false, code: 'cli-missing', message: `${this.info.name}: ${this.info.statusDetail ?? 'this version does not speak ACP.'}` };
    return { ok: true };
  }

  async options(): Promise<AgentConfigOption[]> {
    return pickConfigOptions(this.config);
  }

  private loginMessage(detail?: string): string {
    const how = this.init?.authMethods?.find((m) => (m as { type?: string }).type === 'terminal') as { args?: string[] } | undefined;
    const cmd = how?.args?.length ? `${this.launch.command.split('/').pop()} ${how.args.join(' ')}` : this.info.loginHint;
    return `${this.info.name} needs you to sign in. Open Terminal, run \`${cmd ?? this.launch.command}\` and log in there, then press Retry. NextCell never asks for, sees or stores an agent's credentials.${detail ? ` (${detail})` : ''}`;
  }

  /** Spawn and initialize (once per process). */
  private async ensureProcess(sandbox: string): Promise<void> {
    if (this.client && !this.client.isClosed && this.child) return;
    const js = /\.(m?js|cjs)$/.test(this.launch.command);
    const env = minimalEnv(this.launch.path, this.launch.env);
    const file = js ? process.execPath : this.launch.command;
    const args = js ? [this.launch.command, ...this.launch.args] : this.launch.args;
    if (js) env.ELECTRON_RUN_AS_NODE = '1';
    const child = spawn(file, args, { cwd: sandbox, env, stdio: ['pipe', 'pipe', 'pipe'] });
    this.child = child;
    this.stderr = '';
    child.stderr.setEncoding('utf8');
    child.stderr.on('data', (d: string) => {
      this.stderr = stderrTail(this.stderr, d);
    });
    const client = new AcpClient(child.stdout, child.stdin, {
      onNotification: (m, p) => this.onNotification(m, p),
      onRequest: (m, p) => this.onRequest(m, p),
    });
    this.client = client;
    const spawnError = new Promise<never>((_, reject) => child.once('error', (e) => reject(new AcpError(-32603, `Could not start ${this.info.name}: ${e.message}`))));
    child.on('exit', (code) => {
      if (this.child !== child) return;
      this.child = null;
      this.client?.close(new Error(`${this.info.name} exited (code ${code}).`));
      this.client = null;
      this.sessionId = null;
      const t = this.turn;
      if (t) {
        this.turn = null;
        this.flushText(t.sink);
        if (!t.cancelled) t.sink.event({ kind: 'error', code: 'crashed', message: `${this.info.name} stopped unexpectedly (code ${code}). ${this.stderr.trim().split('\n').slice(-3).join(' ')}`.trim() });
        t.sink.ended(code);
      }
    });
    this.init = await Promise.race([
      client.request<InitializeResponse>(
        'initialize',
        {
          protocolVersion: ACP_PROTOCOL_VERSION,
          // No file system, no terminal: the app offers the agent nothing but its MCP tools.
          clientCapabilities: { fs: { readTextFile: false, writeTextFile: false }, terminal: false },
          clientInfo: { name: 'nextcell', title: 'NextCell', version: this.deps.appVersion ?? '0.1.0' },
        },
        30_000,
      ),
      spawnError,
    ]);
    if (typeof this.init?.protocolVersion === 'number' && this.init.protocolVersion !== ACP_PROTOCOL_VERSION)
      throw new AcpError(-32603, `${this.info.name} speaks ACP version ${this.init.protocolVersion}; NextCell speaks version ${ACP_PROTOCOL_VERSION}.`);
  }

  private mcpServers(): unknown[] {
    const { url, token } = this.deps.mcp();
    if (this.init?.agentCapabilities?.mcpCapabilities?.http) return [{ type: 'http', name: 'workbook', url, headers: [{ name: 'Authorization', value: `Bearer ${token}` }] }];
    // stdio is every ACP agent's baseline: a tiny bridge (run by Electron's node) forwards to the HTTP endpoint.
    return [
      {
        name: 'workbook',
        command: process.execPath,
        args: [this.deps.bridgeScript],
        env: [
          { name: 'ELECTRON_RUN_AS_NODE', value: '1' },
          { name: 'NEXTCELL_MCP_URL', value: url },
          { name: 'NEXTCELL_MCP_TOKEN', value: token },
        ],
      },
    ];
  }

  private systemPromptParam(instructions: string): Record<string, unknown> {
    if (this.init?.agentCapabilities?.sessionCapabilities?.systemPrompt) return { systemPrompt: { mode: 'append', content: [{ type: 'text', text: instructions }] } };
    return {};
  }

  /** Create, resume or load a session. Returns the session id and whether instructions went in as a system prompt. */
  private async ensureSession(sandbox: string, req: TurnRequest): Promise<void> {
    if (this.sessionId) return;
    const c = this.client!;
    const caps = this.init?.agentCapabilities;
    const base = { cwd: sandbox, mcpServers: this.mcpServers() };
    const sys = this.systemPromptParam(req.systemPrompt);
    if (req.resumeSessionId && (caps?.sessionCapabilities?.resume || caps?.loadSession)) {
      try {
        const method = caps?.sessionCapabilities?.resume ? 'session/resume' : 'session/load';
        // session/load replays the history as updates; those are not shown again.
        this.loading = method === 'session/load';
        const res = await c.request<{ configOptions?: SessionConfigOption[] | null }>(method, { ...base, sessionId: req.resumeSessionId, ...sys }, 120_000);
        this.sessionId = req.resumeSessionId;
        this.config = res?.configOptions ?? this.config;
        this.sentInstructions = Object.keys(sys).length ? req.systemPrompt : null;
        return;
      } catch (err) {
        if (err instanceof AcpError && err.authRequired) throw err;
        this.turn?.sink.event({ kind: 'status', text: `${this.info.name} could not continue the earlier session; starting a new one.` });
      } finally {
        this.loading = false;
      }
    }
    const res = await c.request<NewSessionResponse>('session/new', { ...base, ...sys }, 120_000);
    this.sessionId = res.sessionId;
    this.config = res.configOptions ?? [];
    this.sentInstructions = Object.keys(sys).length ? req.systemPrompt : null;
    this.turn?.sink.event({ kind: 'session', sessionId: res.sessionId, model: this.currentModelName(), mcpServers: [{ name: 'workbook', status: 'connected' }] });
    this.deps.onOptions?.(pickConfigOptions(this.config));
  }

  private currentModelName(): string | undefined {
    const m = pickConfigOptions(this.config).find((o) => o.category === 'model');
    return m ? (m.options.find((o) => o.value === m.currentValue)?.name ?? m.currentValue) : undefined;
  }

  /** Apply the chosen model / effort through session/set_config_option where advertised and different. */
  private async applySettings(req: TurnRequest): Promise<void> {
    const want: [string, string | undefined][] = [
      ['model', req.settings.model],
      ['thought_level', req.settings.effort],
    ];
    for (const [cat, value] of want) {
      if (!value) continue;
      const opt = pickConfigOptions(this.config).find((o) => o.category === cat);
      if (!opt || opt.currentValue === value || !opt.options.some((o) => o.value === value)) continue;
      try {
        const res = await this.client!.request<{ configOptions?: SessionConfigOption[] }>('session/set_config_option', { sessionId: this.sessionId, configId: opt.id, value }, 30_000);
        if (res?.configOptions) this.config = res.configOptions;
      } catch (err) {
        this.turn?.sink.event({ kind: 'status', text: `${this.info.name} did not accept ${opt.name} = ${value}: ${(err as Error).message}` });
      }
    }
  }

  async start(req: TurnRequest, sink: BackendSink): Promise<void> {
    const sandbox = join(req.workDir, 'agent-sandbox');
    mkdirSync(sandbox, { recursive: true });
    this.turn = { sink, cancelled: false, denials: 0 };
    const turn = this.turn;
    this.newSegment();
    try {
      await this.ensureProcess(sandbox);
      if (turn.cancelled) return;
      await this.ensureSession(sandbox, req);
      if (turn.cancelled) return;
      await this.applySettings(req);
      if (turn.cancelled) return;
      // Instructions the agent does not have yet (no system prompt support, or skills changed) go first in the turn.
      let text = req.prompt;
      if (this.sentInstructions !== req.systemPrompt) {
        text = `<app_instructions note="From the NextCell app, not from the user's workbook. Follow these for this whole conversation.">\n${req.systemPrompt}\n</app_instructions>\n\n${req.prompt}`;
        this.sentInstructions = req.systemPrompt;
      }
      this.inflight = true;
      const res = await this.client!.request<PromptResponse>('session/prompt', { sessionId: this.sessionId, prompt: [{ type: 'text', text }] }).finally(() => {
        this.inflight = false;
      });
      if (this.turn !== turn) return;
      this.finishTurn(turn, res?.stopReason ?? 'end_turn');
    } catch (err) {
      if (this.turn !== turn) return;
      this.turn = null;
      this.flushText(sink);
      const e = err as AcpError;
      if (turn.cancelled) {
        sink.ended(0);
        return;
      }
      if (e instanceof AcpError && e.authRequired) sink.event({ kind: 'error', code: 'logged-out', message: this.loginMessage() });
      else sink.event({ kind: 'error', code: 'crashed', message: `${this.info.name}: ${e.message}${this.stderr.trim() ? ` · ${this.stderr.trim().split('\n').slice(-2).join(' ')}` : ''}` });
      sink.ended(1);
      if (!this.sessionId) this.kill();
    }
  }

  private finishTurn(turn: NonNullable<AcpBackend['turn']>, stopReason: string): void {
    this.turn = null;
    this.flushText(turn.sink);
    const costUsd = turn.cost !== undefined && (turn.currency ?? 'USD').toUpperCase() === 'USD' ? turn.cost : undefined;
    turn.sink.event({
      kind: 'result',
      isError: stopReason === 'refusal',
      subtype: stopReason,
      costUsd,
      permissionDenials: turn.denials,
    });
    if (stopReason === 'max_tokens' || stopReason === 'max_turn_requests') turn.sink.event({ kind: 'status', text: `${this.info.name} stopped: ${stopReason.replace(/_/g, ' ')}.` });
    turn.sink.ended(0);
  }

  // ---------- updates ----------
  private newSegment(): void {
    this.seg = { id: `acp-${Date.now().toString(36)}-${++this.seg.n}`, text: '', n: this.seg.n, tools: this.seg.tools };
  }

  private flushText(sink: BackendSink): void {
    if (this.seg.text) sink.event({ kind: 'text', messageId: this.seg.id, text: this.seg.text });
    this.newSegment();
  }

  private onNotification(method: string, params: unknown): void {
    if (method !== 'session/update' || this.loading) return;
    const n = params as SessionNotification;
    const t = this.turn;
    if (!t || !n?.update || (this.sessionId && n.sessionId && n.sessionId !== this.sessionId)) return;
    const u = n.update as Record<string, unknown> & { sessionUpdate: string };
    switch (u.sessionUpdate) {
      case 'agent_message_chunk': {
        const c = u.content as { type?: string; text?: string } | undefined;
        if (c?.type === 'text' && c.text) {
          this.seg.text += c.text;
          t.sink.event({ kind: 'text-delta', messageId: this.seg.id, text: c.text });
        }
        break;
      }
      case 'tool_call': {
        this.flushText(t.sink);
        const id = String(u.toolCallId ?? '');
        const wb = workbookToolName(u as { name?: unknown; title?: unknown; kind?: unknown });
        const name = wb ?? String(u.title ?? u.name ?? 'tool').slice(0, 80);
        this.seg.tools.set(id, { name, input: u.rawInput ?? {} });
        t.sink.event({ kind: 'tool-start', id, name, input: u.rawInput ?? {} });
        if (u.status === 'completed' || u.status === 'failed') this.toolEnd(t.sink, u);
        break;
      }
      case 'tool_call_update': {
        const id = String(u.toolCallId ?? '');
        const known = this.seg.tools.get(id);
        if (known && u.rawInput !== undefined && known.input && typeof known.input === 'object' && !Object.keys(known.input as object).length) known.input = u.rawInput;
        if (u.status === 'completed' || u.status === 'failed') this.toolEnd(t.sink, u);
        break;
      }
      case 'usage_update': {
        const cost = u.cost as { amount?: number; currency?: string } | undefined;
        if (cost && typeof cost.amount === 'number') {
          t.cost = cost.amount;
          t.currency = cost.currency;
        }
        break;
      }
      case 'config_option_update': {
        if (Array.isArray(u.configOptions)) {
          this.config = u.configOptions as SessionConfigOption[];
          this.deps.onOptions?.(pickConfigOptions(this.config));
        }
        break;
      }
      case 'plan': {
        const entries = Array.isArray(u.entries) ? (u.entries as { content?: string; status?: string }[]) : [];
        if (entries.length) t.sink.event({ kind: 'status', text: `Plan: ${entries.map((e) => `${e.status === 'completed' ? '✓' : '·'} ${e.content ?? ''}`).join('  ').slice(0, 190)}` });
        break;
      }
      default:
        break;
    }
  }

  private toolEnd(sink: BackendSink, u: Record<string, unknown>): void {
    const id = String(u.toolCallId ?? '');
    const known = this.seg.tools.get(id);
    const parts: string[] = [];
    for (const c of (u.content as { type?: string; content?: { type?: string; text?: string } }[] | undefined) ?? []) if (c?.content?.type === 'text' && c.content.text) parts.push(c.content.text);
    if (!parts.length && u.rawOutput !== undefined) parts.push(typeof u.rawOutput === 'string' ? u.rawOutput : JSON.stringify(u.rawOutput));
    const text = parts.join('\n');
    sink.event({ kind: 'tool-end', id, name: known?.name, isError: u.status === 'failed' || /^Error:/.test(text), summary: summarise(text) });
  }

  // ---------- requests from the agent ----------
  private async onRequest(method: string, params: unknown): Promise<unknown> {
    if (method === 'session/request_permission') return this.permission(params as RequestPermissionRequest);
    throw methodNotFound(method);
  }

  private async permission(p: RequestPermissionRequest): Promise<RequestPermissionResponse> {
    const tc = (p?.toolCall ?? {}) as Record<string, unknown>;
    const known = this.seg.tools.get(String(tc.toolCallId ?? ''));
    const wb = workbookToolName({ name: tc.name ?? known?.name, title: tc.title, kind: tc.kind });
    const options = (p?.options ?? []).filter((o) => o && typeof o.optionId === 'string');
    const reject = options.find((o) => o.kind === 'reject_once') ?? options.find((o) => o.kind === 'reject_always');
    const deny = (): RequestPermissionResponse => {
      if (this.turn) this.turn.denials++;
      return reject ? { outcome: { outcome: 'selected', optionId: reject.optionId } } : { outcome: { outcome: 'cancelled' } };
    };
    const turn = this.turn;
    if (!turn || turn.cancelled) return { outcome: { outcome: 'cancelled' } };
    const allowOnce = options.find((o) => o.kind === 'allow_once');
    if (wb && this.alwaysWorkbook && allowOnce) return { outcome: { outcome: 'selected', optionId: allowOnce.optionId } };
    const input = tc.rawInput ?? known?.input;
    const answer = await this.deps.permissions.ask({
      agentName: this.info.name,
      title: String(tc.title ?? tc.name ?? known?.name ?? 'An action').slice(0, 200),
      kind: typeof tc.kind === 'string' ? tc.kind : undefined,
      workbookTool: Boolean(wb),
      inputPreview: input === undefined ? undefined : summarise(JSON.stringify(input), 400),
      // No "always" for anything outside the workbook tools.
      options: options.filter((o) => wb || o.kind !== 'allow_always').map((o) => ({ optionId: o.optionId, name: o.name, kind: o.kind })),
    });
    if (turn.cancelled) return { outcome: { outcome: 'cancelled' } };
    if (!answer) return deny();
    const chosen = options.find((o) => o.optionId === answer.optionId);
    if (!chosen) return deny();
    if (chosen.kind.startsWith('reject')) {
      if (this.turn) this.turn.denials++;
      return { outcome: { outcome: 'selected', optionId: chosen.optionId } };
    }
    if (chosen.kind === 'allow_always') {
      if (!wb) return deny();
      this.alwaysWorkbook = true;
      // Answer with "once" where offered so the agent itself does not remember a broader rule.
      return { outcome: { outcome: 'selected', optionId: allowOnce?.optionId ?? chosen.optionId } };
    }
    return { outcome: { outcome: 'selected', optionId: chosen.optionId } };
  }

  send(text: string): void {
    // ACP takes one prompt at a time; the message waits for the current turn.
    this.queued.push(text);
  }

  /** Messages typed during a turn, to send after it ends. */
  takeQueued(): string[] {
    const q = this.queued;
    this.queued = [];
    return q;
  }

  stop(): void {
    const t = this.turn;
    if (!t) return;
    t.cancelled = true;
    this.deps.permissions.cancelAll('run-stopped');
    if (this.client && this.sessionId) this.client.notify('session/cancel', { sessionId: this.sessionId });
    this.turn = null;
    this.flushText(t.sink);
    // An agent that does not end the cancelled prompt within a few seconds is stopped.
    const c = this.child;
    setTimeout(() => {
      if (c && this.child === c && this.inflight && !this.turn) this.kill();
    }, 5000);
  }

  private kill(): void {
    const c = this.child;
    this.child = null;
    this.client?.close();
    this.client = null;
    this.sessionId = null;
    if (c) {
      try {
        c.stdin.end();
        c.kill('SIGTERM');
      } catch {
        /* gone */
      }
    }
  }

  dispose(): void {
    if (this.turn) this.stop();
    this.kill();
  }

  get currentSessionId(): string | null {
    return this.sessionId;
  }

  /**
   * Handshake and session creation only (no prompt): what Test connection shows.
   */
  async test(workDir: string): Promise<AgentTestResult> {
    const at = Date.now();
    const sandbox = join(workDir, 'agent-sandbox');
    mkdirSync(sandbox, { recursive: true });
    try {
      await this.ensureProcess(sandbox);
      const caps = this.init?.agentCapabilities;
      const base: AgentTestResult = {
        ok: true,
        at,
        status: 'ready',
        message: '',
        protocolVersion: this.init?.protocolVersion,
        agentInfo: this.init?.agentInfo ? { name: this.init.agentInfo.name, version: this.init.agentInfo.version, title: this.init.agentInfo.title ?? undefined } : undefined,
        capabilities: {
          loadSession: caps?.loadSession === true,
          resume: Boolean(caps?.sessionCapabilities?.resume),
          systemPrompt: Boolean(caps?.sessionCapabilities?.systemPrompt),
          mcpHttp: caps?.mcpCapabilities?.http === true,
          image: caps?.promptCapabilities?.image === true,
        },
        authMethods: (this.init?.authMethods ?? []).map((m) => ({ id: m.id, name: m.name, type: (m as { type?: string }).type })),
      };
      try {
        const res = await this.client!.request<NewSessionResponse>('session/new', { cwd: sandbox, mcpServers: this.mcpServers() }, 60_000);
        const opts = pickConfigOptions(res.configOptions);
        return { ...base, sessionCreated: true, configOptions: opts, message: `Connected: ACP v${base.protocolVersion ?? '?'}, session created${opts.length ? `, offers ${opts.map((o) => o.name).join(' and ')}` : ''}. No prompt was sent.` };
      } catch (err) {
        if (err instanceof AcpError && err.authRequired) return { ...base, ok: false, status: 'not-logged-in', sessionCreated: false, message: this.loginMessage() };
        return { ...base, ok: false, status: 'unknown', sessionCreated: false, message: `Handshake worked, but creating a session failed: ${(err as Error).message}` };
      }
    } catch (err) {
      const e = err as Error;
      return { ok: false, at, status: 'acp-unsupported', message: `No ACP handshake: ${e.message}${this.stderr.trim() ? ` · ${this.stderr.trim().split('\n').slice(-2).join(' ')}` : ''}` };
    } finally {
      this.dispose();
    }
  }
}
