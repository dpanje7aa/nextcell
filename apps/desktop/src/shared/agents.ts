/** Agent choice, discovery, run settings and highlight-to-agent context: types shared by main and renderer. */

export type BackendKind = 'claude-cli' | 'acp';

/**
 * ready: found and usable as far as the app can tell without running it.
 * not-logged-in: the agent reported it needs a login (or `claude auth status` said so).
 * acp-unsupported: the program is installed but this version does not speak ACP (or needs an adapter).
 * not-installed: known agent, not found on this Mac (registry entries: install command shown).
 * unknown: found, but ACP support could not be checked; use Test connection.
 */
export type AgentAvailability = 'ready' | 'not-logged-in' | 'acp-unsupported' | 'not-installed' | 'unknown';

export interface AgentInfo {
  id: string;
  name: string;
  backend: BackendKind;
  source: 'builtin' | 'path' | 'registry' | 'custom';
  status: AgentAvailability;
  /** Why the status is what it is, in plain words. */
  statusDetail?: string;
  /** Absolute path of the program, when found. */
  path?: string;
  version?: string;
  /** The command line used to start it in ACP mode (or the native CLI). */
  command?: string;
  args?: string[];
  /** How to install it, when not installed (shown, never run). */
  installHint?: string;
  /** How to sign in, shown when it reports it is logged out. */
  loginHint?: string;
  /** Who receives the workbook content you send, as far as the app can tell. */
  dataGoesTo: string;
  /** true only for the native Claude backend: the agent gets the workbook tools and nothing else. */
  lockedDown: boolean;
  /** Environment variable NAMES for a custom agent (values live in the Keychain). */
  envNames?: string[];
  /** Env names whose value is stored in the Keychain. */
  envStored?: string[];
  lastTest?: AgentTestResult;
}

export interface RegistryAgent {
  id: string;
  name: string;
  version: string;
  description: string;
  /** e.g. "npx @google/gemini-cli@0.74.1 --acp" */
  command: string;
  website?: string;
  /** Already found on this Mac (then it is listed among the detected agents too). */
  detected: boolean;
}

export interface AgentCatalog {
  agents: AgentInfo[];
  defaultAgentId: string;
  registry: RegistryAgent[];
  registrySource: 'network' | 'cache' | 'bundled' | 'none';
  registryFetchedAt?: number;
  /** Agents the user confirmed once ("this agent can also use its own tools"). */
  confirmedUnlocked: string[];
  /** Keychain (safeStorage) can encrypt values. Without it, env values cannot be stored. */
  keychainAvailable: boolean;
  discoveredAt: number;
  /** The PATH used for discovery (login shell PATH + common locations). */
  searchPath: string;
}

export interface AgentTestResult {
  ok: boolean;
  at: number;
  status: AgentAvailability;
  message: string;
  protocolVersion?: number;
  agentInfo?: { name: string; version?: string; title?: string };
  capabilities?: { loadSession?: boolean; resume?: boolean; systemPrompt?: boolean; mcpHttp?: boolean; image?: boolean };
  authMethods?: { id: string; name: string; type?: string }[];
  /** Model / effort controls the agent advertised in the test session. */
  configOptions?: AgentConfigOption[];
  sessionCreated?: boolean;
}

export interface CustomAgentInput {
  id?: string;
  name: string;
  command: string;
  args: string[];
  envNames: string[];
  /** Values to put in the Keychain (only names present in envNames). Empty string removes a stored value. */
  envValues?: Record<string, string>;
}

/** A model or effort control: the Claude CLI's real options, or an ACP config option. */
export interface AgentConfigOption {
  id: string;
  name: string;
  category: 'model' | 'thought_level';
  currentValue?: string;
  options: { value: string; name: string; description?: string }[];
}

export interface SkillInfo {
  id: string;
  name: string;
  description: string;
  source: 'bundled' | 'user';
  /** Where it was found (user skills). */
  path?: string;
  /** Mentions shell/file/web use that is not available here. */
  needsTools?: boolean;
}

export interface RunSettings {
  agentId?: string;
  model?: string;
  effort?: string;
  /** Skill ids on for this workbook's conversation. */
  skills?: string[];
}

export interface RunSettingsView {
  /** Effective settings for the open workbook (workbook override over app default). */
  effective: Required<Pick<RunSettings, 'agentId'>> & RunSettings;
  workbook: RunSettings;
  defaults: RunSettings;
  agent: AgentInfo | null;
  models: AgentConfigOption | null;
  efforts: AgentConfigOption | null;
  /** Bundled skills plus the user's own (user skills only usable once enabled in settings). */
  skills: SkillInfo[];
  /** User skills the user has allowed to be offered at all (app-wide). */
  enabledUserSkills: string[];
  /** How skills reach this agent. */
  skillDelivery: 'appended-instructions' | 'prepended-instructions';
}

// ---------- highlight-to-agent ----------

export type SelectionItem =
  | { kind: 'component'; id: string; label: string }
  | { kind: 'range'; sheet: string; range: string; label: string }
  /** dataIndex -1: the whole series. value: the number as the chart shows it. */
  | { kind: 'chart-point'; componentId: string; seriesIndex: number; seriesName: string; dataIndex: number; category: string; value?: string; label: string }
  | { kind: 'quote'; text: string; label: string };

/** A permission request from an ACP agent, shown in the app's dialog (deny is the default). */
export interface AgentPermissionRequest {
  id: string;
  agentName: string;
  title: string;
  kind?: string;
  /** The tool call is one of the app's workbook tools. */
  workbookTool: boolean;
  /** A short JSON preview of the tool's input. */
  inputPreview?: string;
  options: { optionId: string; name: string; kind: string }[];
  requestedAt: number;
}

export interface AgentPermissionClosed {
  ids: string[];
  reason: 'answered' | 'run-stopped' | 'cancelled';
}
