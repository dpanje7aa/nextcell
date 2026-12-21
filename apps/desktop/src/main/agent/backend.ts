/**
 * An agent the app can run a turn on. Two implementations:
 * - ClaudeCliBackend: the user's own `claude` binary, headless, locked to the
 *   workbook MCP tools (default; the app never touches credentials).
 * - AcpBackend: any Agent Client Protocol agent over stdio.
 * Both stream the app's normalised AgentEvents.
 */
import type { AgentErrorCode, AgentEvent } from '@shared/ipc';
import type { AgentConfigOption, AgentInfo, RunSettings } from '@shared/agents';

export type Preflight = { ok: true } | { ok: false; code: AgentErrorCode; message: string };

export interface TurnRequest {
  /** The workbook's folder (state files). */
  workDir: string;
  /** The text the agent receives (selection context included). */
  prompt: string;
  /** Session to continue, if this agent has one for this workbook. */
  resumeSessionId?: string;
  settings: RunSettings;
  /** The app's workflow + security prompt and any skill instructions. */
  systemPrompt: string;
}

export interface BackendSink {
  event(e: AgentEvent): void;
  /** The turn is over (process exited or the prompt returned). */
  ended(code: number | null): void;
}

export interface AgentBackend {
  readonly info: AgentInfo;
  preflight(): Promise<Preflight>;
  start(req: TurnRequest, sink: BackendSink): Promise<void>;
  /** A message typed while a turn is running. */
  send(text: string): void;
  /** Cancel the running turn. */
  stop(): void;
  running(): boolean;
  /** Release processes (workbook closed, agent switched). */
  dispose(): void;
  /** Model / effort controls known for this backend (may need a session first). */
  options(): Promise<AgentConfigOption[]>;
}
