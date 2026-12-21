/**
 * Agent choice for the app: discovery (on launch and on demand), the agent
 * settings (default agent, custom agents, per-workbook overrides), model /
 * effort / skill options, and the backend that runs the next turn.
 */
import { existsSync, mkdirSync } from 'node:fs';
import { join } from 'node:path';
import type { AgentCatalog, AgentConfigOption, AgentInfo, AgentTestResult, CustomAgentInput, RunSettings, RunSettingsView, SkillInfo } from '@shared/agents';
import { AcpBackend } from './acpBackend';
import type { AgentBackend } from './backend';
import { ClaudeCliBackend, fallbackModels, probeClaudeModels, type ClaudeModels } from './claudeBackend';
import { AgentConfigStore, cleanSettings, readWorkbookSettings, writeWorkbookSettings, type Encryptor } from './config';
import { discoverLocal, loadRegistry, parseRegistry, parseVersion, resolveCommand, runQuick } from './discovery';
import { NATIVE_CLAUDE_ID } from './knownAgents';
import type { PermissionBroker } from './permissions';
import { buildInstructions } from './prompt';
import { bundledSkills, skillsBlock, userSkills, type LoadedSkill } from './skills';
import { quickPath, resolvedPath } from './shellPath';
import type { ResolvedRun } from './supervisor';

export interface AgentManagerOptions {
  userData: string;
  resourcesDir: string;
  encryptor: Encryptor;
  permissions: PermissionBroker;
  mcp: () => { url: string; token: string };
  mcpConfig: () => object;
  budgetUsd?: number;
  /** The open workbook's folder (per-workbook overrides). */
  workDir: () => string | null;
  appVersion?: string;
  /** Skip the network registry fetch (tests: AGENT_REGISTRY_OFFLINE=1). */
  offlineRegistry?: boolean;
  /** Home folder for user skills (tests). */
  home?: string;
  onCatalog?: (c: AgentCatalog) => void;
}

export class AgentManager {
  readonly config: AgentConfigStore;
  private catalog: AgentCatalog;
  private path = quickPath();
  private discovering: Promise<AgentCatalog> | null = null;
  private models: Promise<ClaudeModels> | null = null;
  private backends = new Map<string, { key: string; backend: AgentBackend }>();

  constructor(private o: AgentManagerOptions) {
    mkdirSync(o.userData, { recursive: true });
    this.config = new AgentConfigStore(o.userData, o.encryptor);
    this.catalog = {
      agents: [],
      defaultAgentId: this.config.get().defaultAgentId,
      registry: [],
      registrySource: 'none',
      confirmedUnlocked: this.config.get().confirmedUnlocked,
      keychainAvailable: process.platform === 'darwin' || o.encryptor.available(),
      discoveredAt: 0,
      searchPath: this.path,
    };
  }

  get claudeBin(): string {
    return process.env.CLAUDE_BIN || 'claude';
  }

  // ---------- discovery ----------
  discover(opts: { refresh?: boolean } = {}): Promise<AgentCatalog> {
    if (this.discovering && !opts.refresh) return this.discovering;
    this.discovering = (async () => {
      this.path = await resolvedPath({ refresh: opts.refresh });
      const extra = process.env.AGENT_EXTRA_PATH;
      if (extra) this.path = `${extra}:${this.path}`;
      const env = { ...process.env, PATH: this.path };
      const [local, reg] = await Promise.all([
        discoverLocal({ path: this.path, env, claudeBin: this.claudeBin }),
        loadRegistry({
          cacheFile: join(this.o.userData, 'acp-registry-cache.json'),
          snapshotFile: join(this.o.resourcesDir, 'acp-registry-snapshot.json'),
          offline: this.o.offlineRegistry,
        }),
      ]);
      const custom = await Promise.all(this.config.get().custom.map((c) => this.customInfo(c.id, env)));
      const agents = [...local, ...custom.filter((a): a is AgentInfo => a !== null)];
      const tests = this.config.get().lastTests;
      for (const a of agents) {
        const t = tests[a.id];
        if (!t) continue;
        a.lastTest = t;
        // A newer test result about login wins over the offline guess.
        if (a.backend === 'acp' && a.status !== 'not-installed' && a.status !== 'acp-unsupported') a.status = t.status;
      }
      const detected = new Set(agents.filter((a) => a.status !== 'not-installed' && a.status !== 'acp-unsupported').map((a) => a.id));
      const cfg = this.config.get();
      this.catalog = {
        agents,
        defaultAgentId: agents.some((a) => a.id === cfg.defaultAgentId) ? cfg.defaultAgentId : NATIVE_CLAUDE_ID,
        registry: parseRegistry(reg.json, detected),
        registrySource: reg.source,
        registryFetchedAt: reg.fetchedAt,
        confirmedUnlocked: cfg.confirmedUnlocked,
        keychainAvailable: process.platform === 'darwin' || this.o.encryptor.available(),
        discoveredAt: Date.now(),
        searchPath: this.path,
      };
      this.o.onCatalog?.(this.catalog);
      return this.catalog;
    })();
    return this.discovering;
  }

  private async customInfo(id: string, env: NodeJS.ProcessEnv): Promise<AgentInfo | null> {
    const c = this.config.get().custom.find((x) => x.id === id);
    if (!c) return null;
    const p = resolveCommand(c.command, this.path);
    let version: string | undefined;
    if (p) {
      const v = await runQuick(p, ['--version'], env, 5000);
      version = v.code === 0 ? parseVersion(v.stdout) : undefined;
    }
    return {
      id: c.id,
      name: c.name,
      backend: 'acp',
      source: 'custom',
      status: p ? 'unknown' : 'not-installed',
      statusDetail: p ? 'Custom agent: use Test connection to check it.' : `"${c.command}" was not found on your PATH.`,
      path: p ?? undefined,
      version,
      command: p ?? c.command,
      args: c.args,
      dataGoesTo: 'Unknown: depends on how this agent is configured',
      lockedDown: false,
      envNames: c.envNames,
      envStored: this.config.storedEnvNames(c.id),
    };
  }

  getCatalog(): AgentCatalog {
    return { ...this.catalog, confirmedUnlocked: this.config.get().confirmedUnlocked, defaultAgentId: this.config.get().defaultAgentId };
  }

  agent(id: string): AgentInfo | null {
    return this.catalog.agents.find((a) => a.id === id) ?? null;
  }

  // ---------- settings ----------
  effective(): RunSettings & { agentId: string } {
    const cfg = this.config.get();
    const wb = readWorkbookSettings(this.o.workDir());
    const agentId = wb.agentId ?? cfg.defaults.agentId ?? cfg.defaultAgentId ?? NATIVE_CLAUDE_ID;
    // Model and effort belong to an agent: a workbook's choice for another agent does not carry over.
    const sameAgent = (s: RunSettings) => !s.agentId || s.agentId === agentId;
    const model = (sameAgent(wb) ? wb.model : undefined) ?? (cfg.defaults.agentId === agentId || !cfg.defaults.agentId ? cfg.defaults.model : undefined);
    const effort = (sameAgent(wb) ? wb.effort : undefined) ?? (cfg.defaults.agentId === agentId || !cfg.defaults.agentId ? cfg.defaults.effort : undefined);
    const skills = wb.skills ?? cfg.defaults.skills ?? [];
    return { agentId, model, effort, skills };
  }

  /** Save run settings for the open workbook, or as the app default. */
  setRunSettings(patch: RunSettings, scope: 'workbook' | 'default'): void {
    const clean = cleanSettings(patch);
    if (scope === 'default' || !this.o.workDir()) {
      if (clean.agentId) this.config.setDefault(clean.agentId);
      this.config.setDefaults({ ...clean, agentId: clean.agentId ?? this.effective().agentId });
      return;
    }
    const dir = this.o.workDir()!;
    const cur = readWorkbookSettings(dir);
    const next: RunSettings = { ...cur, ...clean };
    // Choosing another agent drops the model/effort chosen for the previous one.
    if (clean.agentId && clean.agentId !== (cur.agentId ?? this.effective().agentId) && !('model' in patch)) {
      delete next.model;
      delete next.effort;
    }
    if (!next.agentId) next.agentId = this.effective().agentId;
    writeWorkbookSettings(dir, next);
  }

  clearWorkbookOverride(): void {
    const dir = this.o.workDir();
    if (dir) writeWorkbookSettings(dir, {});
  }

  claudeModels(): Promise<ClaudeModels> {
    if (!this.models)
      this.models = probeClaudeModels(this.claudeBin, this.path).then((m) => {
        if (!m) {
          this.models = null; // try again next time
          return fallbackModels();
        }
        return m;
      });
    return this.models;
  }

  allSkills(): LoadedSkill[] {
    return [...bundledSkills(join(this.o.resourcesDir, 'nextcell-skills')), ...userSkills(this.o.home)];
  }

  /** Skills that may run: bundled ones, and user skills the user enabled in settings. */
  private chosenSkills(ids: string[]): LoadedSkill[] {
    const enabledUser = new Set(this.config.get().enabledUserSkills);
    return this.allSkills().filter((s) => ids.includes(s.id) && (s.source === 'bundled' || enabledUser.has(s.id)));
  }

  async view(): Promise<RunSettingsView> {
    const eff = this.effective();
    const cfg = this.config.get();
    const agent = this.agent(eff.agentId);
    let models: AgentConfigOption | null = null;
    let efforts: AgentConfigOption | null = null;
    if (!agent || agent.backend === 'claude-cli') {
      const m = await this.claudeModels();
      models = m.models;
      // Only the levels the chosen model accepts.
      const levels = m.effortsByModel[eff.model ?? 'default'] ?? m.efforts.options.map((o) => o.value);
      efforts = levels.length ? { ...m.efforts, options: m.efforts.options.filter((o) => levels.includes(o.value)) } : null;
    } else {
      const live = await this.backends.get(agent.id)?.backend.options().catch(() => []);
      const known = live?.length ? live : (cfg.knownOptions[agent.id] ?? []);
      models = known.find((o) => o.category === 'model') ?? null;
      efforts = known.find((o) => o.category === 'thought_level') ?? null;
    }
    const skills: SkillInfo[] = this.allSkills().map(({ body: _b, ...s }) => s);
    return {
      effective: eff,
      workbook: readWorkbookSettings(this.o.workDir()),
      defaults: cfg.defaults,
      agent,
      models,
      efforts,
      skills,
      enabledUserSkills: cfg.enabledUserSkills,
      skillDelivery: agent?.backend === 'acp' ? 'prepended-instructions' : 'appended-instructions',
    };
  }

  // ---------- backends ----------
  private bridgeScript(): string {
    return join(this.o.resourcesDir, 'mcp-stdio-bridge.mjs');
  }

  /** The backend for an agent; the same instance while its launch settings do not change. */
  backendFor(agent: AgentInfo): AgentBackend {
    if (agent.backend === 'claude-cli') {
      const key = `claude|${this.claudeBin}`;
      const hit = this.backends.get(agent.id);
      if (hit && hit.key === key) return hit.backend;
      const b = new ClaudeCliBackend({
        info: agent,
        bin: () => this.claudeBin,
        budgetUsd: this.o.budgetUsd,
        mcpConfig: this.o.mcpConfig,
        path: () => this.path,
        models: () => this.claudeModels(),
      });
      this.backends.set(agent.id, { key, backend: b });
      return b;
    }
    const env = agent.source === 'custom' ? this.config.envFor(agent.id) : {};
    const command = agent.command ?? agent.path ?? '';
    const key = JSON.stringify([command, agent.args, Object.keys(env).sort(), this.path.length]);
    const hit = this.backends.get(agent.id);
    if (hit && hit.key === key) return hit.backend;
    hit?.backend.dispose();
    const b = new AcpBackend(agent, { command, args: agent.args ?? [], env, path: this.path }, {
      mcp: this.o.mcp,
      bridgeScript: this.bridgeScript(),
      permissions: this.o.permissions,
      appVersion: this.o.appVersion,
      onOptions: (opts) => this.config.recordOptions(agent.id, opts),
    });
    this.backends.set(agent.id, { key, backend: b });
    return b;
  }

  /** For the supervisor: backend, settings and full instructions for the next turn. */
  resolve(): ResolvedRun {
    const eff = this.effective();
    const agent = this.agent(eff.agentId) ?? this.agent(NATIVE_CLAUDE_ID);
    if (!agent) throw new Error('Agents are still being detected. Try again in a moment.');
    const settings: RunSettings = agent.id === eff.agentId ? eff : { agentId: agent.id, skills: eff.skills };
    const block = skillsBlock(this.chosenSkills(settings.skills ?? []));
    return { backend: this.backendFor(agent), settings, systemPrompt: buildInstructions(agent.backend, block) };
  }

  /** The agent and settings the next turn would use, without waiting for discovery. */
  peek(): { agent: AgentInfo; settings: RunSettings } | null {
    const eff = this.effective();
    const agent = this.agent(eff.agentId);
    return agent ? { agent, settings: eff } : null;
  }

  /** Handshake and session creation only; never sends a prompt. */
  async test(id: string, scratchDir: string): Promise<AgentTestResult> {
    const agent = this.agent(id);
    if (!agent) return { ok: false, at: Date.now(), status: 'not-installed', message: 'Unknown agent.' };
    let r: AgentTestResult;
    if (agent.backend === 'claude-cli') {
      const b = new ClaudeCliBackend({ info: agent, bin: () => this.claudeBin, mcpConfig: this.o.mcpConfig, path: () => this.path });
      const pre = await b.preflight();
      const m = pre.ok ? await this.claudeModels() : null;
      r = pre.ok
        ? { ok: true, at: Date.now(), status: 'ready', message: `Claude Code is installed and signed in. ${m?.source === 'cli' ? `${m.models.options.length} models offered.` : ''} No prompt was sent.`.trim(), configOptions: m ? [m.models, m.efforts] : undefined }
        : { ok: false, at: Date.now(), status: pre.code === 'logged-out' ? 'not-logged-in' : 'not-installed', message: pre.message };
    } else {
      if (!agent.command && !agent.path) return { ok: false, at: Date.now(), status: 'not-installed', message: `${agent.name} is not installed. ${agent.installHint ?? ''}`.trim() };
      if (!existsSync(scratchDir)) mkdirSync(scratchDir, { recursive: true });
      const env = agent.source === 'custom' ? this.config.envFor(agent.id) : {};
      const b = new AcpBackend(agent, { command: agent.command ?? agent.path!, args: agent.args ?? [], env, path: this.path }, {
        mcp: this.o.mcp,
        bridgeScript: this.bridgeScript(),
        permissions: this.o.permissions,
        appVersion: this.o.appVersion,
      });
      r = await b.test(scratchDir);
    }
    this.config.recordTest(id, r);
    const a = this.agent(id);
    if (a) {
      a.lastTest = r;
      if (a.backend === 'acp' || r.status === 'not-logged-in') a.status = r.status;
    }
    this.o.onCatalog?.(this.getCatalog());
    return r;
  }

  saveCustom(input: CustomAgentInput): Promise<AgentCatalog> {
    this.config.saveCustom(input);
    return this.discover({ refresh: false }).then(() => this.discover({ refresh: true }));
  }

  removeCustom(id: string): Promise<AgentCatalog> {
    this.config.removeCustom(id);
    this.backends.get(id)?.backend.dispose();
    this.backends.delete(id);
    return this.discover({ refresh: true });
  }

  disposeAll(): void {
    for (const { backend } of this.backends.values()) backend.dispose();
    this.backends.clear();
  }
}
