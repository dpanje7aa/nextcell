/**
 * Agent settings in userData:
 * - agents.json: default agent, custom agents (command, args, env var NAMES),
 *   app-default run settings, one-time confirmations, last test results.
 * - agent-secrets.bin: env var VALUES for custom agents, encrypted with
 *   Electron safeStorage (macOS Keychain). Never written in plain text; when
 *   encryption is unavailable, values are refused.
 * Per-workbook overrides live in <workDir>/agent-settings.json.
 */
import { randomUUID } from 'node:crypto';
import { existsSync, readFileSync, renameSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import type { AgentConfigOption, AgentTestResult, CustomAgentInput, RunSettings } from '@shared/agents';
import { NATIVE_CLAUDE_ID } from './knownAgents';

export interface Encryptor {
  available(): boolean;
  encrypt(plain: string): Buffer;
  decrypt(data: Buffer): string;
}

export interface CustomAgent {
  id: string;
  name: string;
  command: string;
  args: string[];
  envNames: string[];
}

export interface AgentsFile {
  version: 1;
  defaultAgentId: string;
  custom: CustomAgent[];
  defaults: RunSettings;
  confirmedUnlocked: string[];
  /** User skills the user switched on in settings (ids); bundled skills need no entry. */
  enabledUserSkills: string[];
  lastTests: Record<string, AgentTestResult>;
  /** Last model/effort options an agent advertised (shown before a session exists). */
  knownOptions: Record<string, AgentConfigOption[]>;
}

const ENV_NAME = /^[A-Za-z_][A-Za-z0-9_]{0,63}$/;
/** Never let a custom agent override these from the Keychain store. */
const RESERVED_ENV = new Set(['PATH', 'HOME', 'USER', 'LOGNAME', 'SHELL', 'TMPDIR', 'ELECTRON_RUN_AS_NODE', 'NODE_OPTIONS', 'DYLD_INSERT_LIBRARIES', 'LD_PRELOAD']);

function writeAtomic(path: string, data: string | Buffer, mode = 0o600): void {
  writeFileSync(`${path}.tmp`, data, { mode });
  renameSync(`${path}.tmp`, path);
}

export function emptyAgentsFile(): AgentsFile {
  return { version: 1, defaultAgentId: NATIVE_CLAUDE_ID, custom: [], defaults: {}, confirmedUnlocked: [], enabledUserSkills: [], lastTests: {}, knownOptions: {} };
}

export class AgentConfigStore {
  private data: AgentsFile;
  private readonly file: string;
  private readonly secretsFile: string;

  constructor(
    private dir: string,
    private enc: Encryptor,
  ) {
    this.file = join(dir, 'agents.json');
    this.secretsFile = join(dir, 'agent-secrets.bin');
    this.data = emptyAgentsFile();
    try {
      const raw = JSON.parse(readFileSync(this.file, 'utf8')) as Partial<AgentsFile>;
      this.data = { ...emptyAgentsFile(), ...raw, version: 1 };
    } catch {
      /* first launch */
    }
  }

  get(): AgentsFile {
    return this.data;
  }

  private save(): void {
    writeAtomic(this.file, JSON.stringify(this.data, null, 2), 0o644);
  }

  update(fn: (d: AgentsFile) => void): AgentsFile {
    fn(this.data);
    this.save();
    return this.data;
  }

  setDefault(id: string): void {
    this.update((d) => {
      d.defaultAgentId = id;
    });
  }

  setDefaults(patch: RunSettings): void {
    this.update((d) => {
      d.defaults = cleanSettings({ ...d.defaults, ...patch });
    });
  }

  confirmUnlocked(id: string): void {
    this.update((d) => {
      if (!d.confirmedUnlocked.includes(id)) d.confirmedUnlocked.push(id);
    });
  }

  setUserSkillEnabled(id: string, on: boolean): void {
    this.update((d) => {
      d.enabledUserSkills = on ? [...new Set([...d.enabledUserSkills, id])] : d.enabledUserSkills.filter((s) => s !== id);
    });
  }

  recordTest(id: string, r: AgentTestResult): void {
    this.update((d) => {
      d.lastTests[id] = r;
      if (r.configOptions?.length) d.knownOptions[id] = r.configOptions;
    });
  }

  recordOptions(id: string, opts: AgentConfigOption[]): void {
    if (!opts.length) return;
    this.update((d) => {
      d.knownOptions[id] = opts;
    });
  }

  // ---------- custom agents ----------
  saveCustom(input: CustomAgentInput): CustomAgent {
    const name = String(input.name ?? '').trim().slice(0, 80);
    const command = String(input.command ?? '').trim();
    if (!name) throw new Error('Give the agent a name.');
    if (!command) throw new Error('Give the command that starts the agent in ACP mode.');
    const args = (input.args ?? []).map((a) => String(a)).slice(0, 40);
    const envNames = [...new Set((input.envNames ?? []).map((n) => String(n).trim()).filter(Boolean))];
    for (const n of envNames) {
      if (!ENV_NAME.test(n)) throw new Error(`"${n}" is not a valid environment variable name.`);
      if (RESERVED_ENV.has(n)) throw new Error(`${n} cannot be set for an agent.`);
    }
    const id = input.id && this.data.custom.some((c) => c.id === input.id) ? input.id : `custom-${randomUUID().slice(0, 8)}`;
    const entry: CustomAgent = { id, name, command, args, envNames };
    const values = input.envValues ?? {};
    const toStore = Object.entries(values).filter(([k]) => envNames.includes(k));
    if (toStore.some(([, v]) => v !== '') && !this.enc.available()) throw new Error('The macOS Keychain is not available, so environment values cannot be stored. Set them in your shell instead.');
    this.update((d) => {
      d.custom = [...d.custom.filter((c) => c.id !== id), entry];
    });
    const secrets = this.readSecrets();
    const mine = { ...(secrets[id] ?? {}) };
    for (const [k, v] of toStore) {
      if (v === '') delete mine[k];
      else mine[k] = String(v);
    }
    // Drop values for names no longer listed.
    for (const k of Object.keys(mine)) if (!envNames.includes(k)) delete mine[k];
    secrets[id] = mine;
    this.writeSecrets(secrets);
    return entry;
  }

  removeCustom(id: string): void {
    this.update((d) => {
      d.custom = d.custom.filter((c) => c.id !== id);
      if (d.defaultAgentId === id) d.defaultAgentId = NATIVE_CLAUDE_ID;
      d.confirmedUnlocked = d.confirmedUnlocked.filter((x) => x !== id);
      delete d.lastTests[id];
      delete d.knownOptions[id];
    });
    const s = this.readSecrets();
    if (s[id]) {
      delete s[id];
      this.writeSecrets(s);
    }
  }

  /** Names whose value is stored (never the values). */
  storedEnvNames(id: string): string[] {
    return Object.keys(this.readSecrets()[id] ?? {});
  }

  /** Decrypted env values for spawning the agent (main process only). */
  envFor(id: string): Record<string, string> {
    const c = this.data.custom.find((x) => x.id === id);
    if (!c) return {};
    const mine = this.readSecrets()[id] ?? {};
    return Object.fromEntries(Object.entries(mine).filter(([k]) => c.envNames.includes(k)));
  }

  private readSecrets(): Record<string, Record<string, string>> {
    if (!existsSync(this.secretsFile) || !this.enc.available()) return {};
    try {
      return JSON.parse(this.enc.decrypt(readFileSync(this.secretsFile))) as Record<string, Record<string, string>>;
    } catch {
      return {};
    }
  }

  private writeSecrets(s: Record<string, Record<string, string>>): void {
    const empty = Object.values(s).every((v) => !Object.keys(v).length);
    if (empty && !existsSync(this.secretsFile)) return;
    if (!this.enc.available()) return;
    writeAtomic(this.secretsFile, this.enc.encrypt(JSON.stringify(s)));
  }
}

export function cleanSettings(s: RunSettings): RunSettings {
  const out: RunSettings = {};
  if (typeof s.agentId === 'string' && s.agentId) out.agentId = s.agentId.slice(0, 80);
  if (typeof s.model === 'string' && s.model) out.model = s.model.slice(0, 120);
  if (typeof s.effort === 'string' && s.effort) out.effort = s.effort.slice(0, 40);
  if (Array.isArray(s.skills)) out.skills = [...new Set(s.skills.filter((x) => typeof x === 'string').map((x) => x.slice(0, 120)))].slice(0, 20);
  return out;
}

/** Per-workbook overrides (<workDir>/agent-settings.json). */
export function readWorkbookSettings(workDir: string | null): RunSettings {
  if (!workDir) return {};
  try {
    return cleanSettings(JSON.parse(readFileSync(join(workDir, 'agent-settings.json'), 'utf8')) as RunSettings);
  } catch {
    return {};
  }
}

export function writeWorkbookSettings(workDir: string, s: RunSettings): void {
  writeAtomic(join(workDir, 'agent-settings.json'), JSON.stringify(cleanSettings(s), null, 2), 0o644);
}
