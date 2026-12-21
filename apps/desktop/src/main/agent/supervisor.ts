/**
 * Runs the conversation for the open workbook on the chosen agent backend
 * (native Claude CLI by default, or an ACP agent), keeps the chat log and the
 * per-workbook session state, and turns everything into AgentEvents.
 *
 * Session state (<workDir>/session.json): the Claude session id (`sessionId`)
 * and, per ACP agent, its session id. A stored session is resumed only for
 * the same file contents and the same agent.
 */
import { EventEmitter } from 'node:events';
import { appendFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import type { AgentErrorCode, AgentEvent, AgentStatus } from '@shared/ipc';
import type { AgentInfo, RunSettings } from '@shared/agents';
import type { AgentBackend } from './backend';
import { ClaudeCliBackend } from './claudeBackend';
import { INITIAL_PROMPT, WORKFLOW_PROMPT } from './prompt';
import { NATIVE_CLAUDE_ID } from './knownAgents';

export { agentArgs, agentEnv } from './claudeBackend';

export interface SupervisorOptions {
  /** Path or name of the claude binary; CLAUDE_BIN overrides. */
  bin?: string;
  budgetUsd?: number;
  model?: string;
  /** Returns the --mcp-config JSON for this run. */
  mcpConfig: () => object;
  mcpTransport: 'http' | 'stdio';
  /**
   * Picks the backend, settings and instructions for the next turn. Without
   * it the native Claude CLI runs with the app's workflow prompt.
   */
  resolve?: () => ResolvedRun | Promise<ResolvedRun>;
  /** Synchronous best guess of the next agent, for status (no waiting on discovery). */
  peek?: () => { agent: AgentInfo; settings: RunSettings } | null;
}

export interface ResolvedRun {
  backend: AgentBackend;
  settings: RunSettings;
  systemPrompt: string;
}

export interface SupervisorEvents {
  event: [AgentEvent];
  status: [AgentStatus];
}

interface Persisted {
  /** Native Claude Code session id. */
  sessionId?: string;
  /** ACP agents' session ids, by agent id. */
  agentSessions?: Record<string, string>;
  totalCostUsd?: number;
  /** SHA-256 of the workbook file the session was held about. A session is only resumed for the same contents. */
  contentHash?: string;
  /** The agent the last turn ran on. */
  lastAgentId?: string;
}

const NATIVE_INFO: AgentInfo = {
  id: NATIVE_CLAUDE_ID,
  name: 'Claude Code',
  backend: 'claude-cli',
  source: 'builtin',
  status: 'ready',
  dataGoesTo: 'Anthropic (through your own Claude Code login)',
  lockedDown: true,
};

export class AgentSupervisor extends EventEmitter<SupervisorEvents> {
  private workDir: string | null = null;
  private contentHash: string | undefined;
  private persisted: Persisted = {};
  private log: AgentEvent[] = [];
  private state: AgentStatus['state'] = 'idle';
  private lastError?: { code: AgentErrorCode; message: string };
  /** Bumped by stop(): a start() still in preflight when Stop is pressed must not go on to spawn. */
  private runSeq = 0;
  /** The stored session was dropped because the file changed; said once in the chat. */
  private staleSessionNote = false;
  private backend: AgentBackend | null = null;
  private fallback: ClaudeCliBackend;
  /** Messages typed while an ACP turn runs (ACP takes one prompt at a time). */
  private queue: string[] = [];
  private current: { agent: AgentInfo; settings: RunSettings } | null = null;
  private lastRun: { agent: AgentInfo; settings: RunSettings } | null = null;

  constructor(private opts: SupervisorOptions) {
    super();
    this.fallback = new ClaudeCliBackend({
      info: NATIVE_INFO,
      bin: () => this.bin,
      budgetUsd: opts.budgetUsd,
      mcpConfig: opts.mcpConfig,
    });
  }

  get bin(): string {
    return process.env.CLAUDE_BIN || this.opts.bin || 'claude';
  }

  /**
   * Bind to a workbook's working folder; loads stored session and chat. A
   * stored session is resumed only if it was held about the same file contents.
   */
  attach(workDir: string, contentHash?: string): void {
    this.stop();
    this.disposeBackend();
    this.workDir = workDir;
    this.contentHash = contentHash;
    this.persisted = {};
    this.log = [];
    this.lastError = undefined;
    this.state = 'idle';
    this.queue = [];
    try {
      this.persisted = JSON.parse(readFileSync(join(workDir, 'session.json'), 'utf8')) as Persisted;
    } catch {
      /* none yet */
    }
    const hadAny = Boolean(this.persisted.sessionId || Object.keys(this.persisted.agentSessions ?? {}).length);
    if (hadAny && this.persisted.contentHash !== contentHash) {
      // The file changed (or the session predates hashing): never resume silently.
      this.persisted = { totalCostUsd: this.persisted.totalCostUsd };
      this.staleSessionNote = true;
    } else this.staleSessionNote = false;
    try {
      const lines = readFileSync(join(workDir, 'chat.jsonl'), 'utf8').split('\n').filter(Boolean);
      this.log = lines.map((l) => JSON.parse(l) as AgentEvent);
    } catch {
      /* none yet */
    }
    if (this.staleSessionNote)
      this.log.push({ kind: 'status', text: 'The workbook file changed since this conversation. The earlier Claude session will not be resumed; the next run starts a new one.' });
    this.emitStatus();
  }

  history(): AgentEvent[] {
    return this.log;
  }

  /** Which agent and settings the next turn would use. */
  private peek(): { agent: AgentInfo; settings: RunSettings } {
    if (this.current) return this.current;
    try {
      const p = this.opts.peek?.();
      if (p) return p;
    } catch {
      /* fall back */
    }
    if (this.lastRun) return this.lastRun;
    return { agent: NATIVE_INFO, settings: { agentId: NATIVE_CLAUDE_ID } };
  }

  private sessionFor(agentId: string): string | undefined {
    return agentId === NATIVE_CLAUDE_ID ? this.persisted.sessionId : this.persisted.agentSessions?.[agentId];
  }

  status(): AgentStatus {
    const { agent, settings } = this.peek();
    const sessionId = this.sessionFor(agent.id);
    return {
      state: this.state,
      sessionId,
      canResume: Boolean(sessionId),
      totalCostUsd: this.persisted.totalCostUsd ?? 0,
      error: this.state === 'error' ? this.lastError : undefined,
      mcpTransport: this.opts.mcpTransport,
      agentId: agent.id,
      agentName: agent.name,
      backend: agent.backend,
      lockedDown: agent.lockedDown,
      dataGoesTo: agent.dataGoesTo,
      model: settings.model,
      effort: settings.effort,
    };
  }

  /** Re-announce the status (settings or the chosen agent changed). */
  refresh(): void {
    this.emitStatus();
  }

  private emitStatus(): void {
    this.emit('status', this.status());
  }

  private record(e: AgentEvent): void {
    if (e.kind !== 'text-delta') {
      this.log.push(e);
      if (this.workDir) appendFileSync(join(this.workDir, 'chat.jsonl'), `${JSON.stringify(e)}\n`);
    }
    this.emit('event', e);
  }

  private fail(code: AgentErrorCode, message: string): void {
    this.lastError = { code, message };
    this.state = 'error';
    this.record({ kind: 'error', code, message });
    this.emitStatus();
  }

  private save(): void {
    if (this.workDir) writeFileSync(join(this.workDir, 'session.json'), JSON.stringify(this.persisted, null, 2));
  }

  /** Check the default CLI exists and is signed in (kept for callers and tests). */
  preflight() {
    return this.fallback.preflight();
  }

  isRunning(): boolean {
    return this.backend?.running() ?? false;
  }

  private disposeBackend(): void {
    this.backend?.dispose();
    this.backend = null;
  }

  /**
   * Start a turn. With no prompt, kicks off the build workflow. `display` is
   * what the chat shows as the user's message (the prompt may carry a
   * selection block in front of it).
   */
  async start(prompt?: string, display?: string): Promise<void> {
    if (!this.workDir) throw new Error('No workbook open');
    if (this.backend?.running() || this.state === 'running') {
      if (prompt) {
        this.record({ kind: 'user', text: display ?? prompt });
        if (this.backend instanceof ClaudeCliBackend) this.backend.send(prompt);
        else {
          this.queue.push(prompt);
          this.record({ kind: 'status', text: 'Queued: sent when the current reply finishes.' });
        }
      }
      return;
    }
    const seq = ++this.runSeq;
    this.state = 'starting';
    this.lastError = undefined;
    this.emitStatus();
    let run: ResolvedRun;
    try {
      run = this.opts.resolve ? await this.opts.resolve() : { backend: this.fallback, settings: { agentId: NATIVE_CLAUDE_ID, model: this.opts.model }, systemPrompt: WORKFLOW_PROMPT };
    } catch (err) {
      if (seq !== this.runSeq) return;
      this.fail('unknown', (err as Error).message);
      return;
    }
    if (seq !== this.runSeq) return;
    if (this.backend && this.backend !== run.backend) {
      // Another agent (or the same agent's new settings object): the old one is released.
      if (this.backend.info.id !== run.backend.info.id)
        this.record({ kind: 'status', text: `Now using ${run.backend.info.name}. It does not see the earlier messages of this chat; describe what you need again if it matters.` });
      this.disposeBackend();
    }
    this.backend = run.backend;
    this.current = { agent: run.backend.info, settings: run.settings };
    this.lastRun = this.current;
    const pre = await run.backend.preflight();
    if (seq !== this.runSeq || run.backend.running()) {
      this.current = null;
      return; // stopped (or another start won) while checking the agent
    }
    if (!pre.ok) {
      this.current = null;
      this.fail(pre.code, pre.message);
      return;
    }
    const agentId = run.backend.info.id;
    const text = prompt ?? INITIAL_PROMPT;
    this.state = 'running';
    this.emitStatus();
    this.record({ kind: 'user', text: display ?? prompt ?? 'Build a dashboard for this workbook.' });
    this.persisted.lastAgentId = agentId;
    const backend = run.backend;
    let ended = false;
    await backend.start(
      { workDir: this.workDir, prompt: text, resumeSessionId: this.sessionFor(agentId), settings: run.settings, systemPrompt: run.systemPrompt },
      {
        event: (e) => {
          if (seq !== this.runSeq) return;
          this.onEvent(e, agentId);
        },
        ended: (code) => {
          if (ended || seq !== this.runSeq) return;
          ended = true;
          this.record({ kind: 'exit', code });
          this.current = null;
          if (this.state !== 'error') this.state = 'idle';
          this.emitStatus();
          const next = this.queue.splice(0).join('\n\n');
          if (next && this.state === 'idle') void this.start(next, undefined).catch(() => undefined);
        },
      },
    );
  }

  private onEvent(e: AgentEvent, agentId: string): void {
    if (e.kind === 'session' && e.sessionId) {
      if (agentId === NATIVE_CLAUDE_ID) this.persisted.sessionId = e.sessionId;
      else this.persisted.agentSessions = { ...(this.persisted.agentSessions ?? {}), [agentId]: e.sessionId };
      this.persisted.contentHash = this.contentHash;
      this.save();
      const wb = e.mcpServers?.find((s) => s.name === 'workbook');
      if (wb && wb.status !== 'connected') {
        this.record(e);
        this.fail('mcp', `The app's workbook tools did not connect (status: ${wb.status}).`);
        return;
      }
    }
    if (e.kind === 'result') {
      this.persisted.totalCostUsd = (this.persisted.totalCostUsd ?? 0) + (e.costUsd ?? 0);
      this.save();
      this.record(e);
      this.emitStatus();
      return;
    }
    if (e.kind === 'error') {
      // The same failure often arrives twice (event + result); show it once.
      if (this.state === 'error' && this.lastError?.code === e.code) return;
      this.record(e);
      this.lastError = { code: e.code, message: e.message };
      this.state = 'error';
      this.emitStatus();
      return;
    }
    this.record(e);
  }

  stop(): void {
    this.runSeq++;
    const wasRunning = this.backend?.running() ?? false;
    this.queue = [];
    this.backend?.stop();
    this.current = null;
    if (wasRunning || this.state === 'starting' || this.state === 'running') {
      this.state = 'idle';
      this.emitStatus();
    }
  }

  /** Release the agent process (workbook closed, app quitting, agent switched). */
  dispose(): void {
    this.stop();
    this.disposeBackend();
  }

  /** Forget the stored session (start fresh next time), e.g. after the file changed. */
  resetSession(contentHash?: string): void {
    this.persisted.sessionId = undefined;
    this.persisted.agentSessions = undefined;
    if (contentHash) this.contentHash = contentHash;
    this.persisted.contentHash = this.contentHash;
    this.save();
    this.disposeBackend();
    this.emitStatus();
  }
}
