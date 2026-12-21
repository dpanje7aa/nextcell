/**
 * Agents NextCell knows how to start in ACP mode, from the ACP registry
 * (https://cdn.agentclientprotocol.com/registry/v1/latest/registry.json, read
 * 2026-12-20) and https://agentclientprotocol.com/get-started/agents.
 *
 * No agent-specific restrictive flags are passed: none of these agents is
 * installed on the machine this was built on, so none could be verified.
 * The app relies on what ACP itself allows (no fs/terminal client
 * capabilities, empty working folder, minimal environment, permission dialog).
 */
export interface KnownAgent {
  id: string;
  name: string;
  /** Programs that run the agent in ACP mode (first found wins). */
  bins: string[];
  acpArgs: string[];
  /** Substring of `<bin> --help` that shows this version speaks ACP; omitted = cannot check offline. */
  acpHelpMarker?: string;
  /** Installed program that needs a separate ACP adapter (e.g. `codex` needs `codex-acp`). */
  baseBins?: string[];
  adapterHint?: string;
  installHint: string;
  loginHint: string;
  dataGoesTo: string;
  registryId?: string;
}

export const KNOWN_AGENTS: KnownAgent[] = [
  {
    id: 'claude-acp',
    name: 'Claude (ACP adapter)',
    bins: ['claude-agent-acp'],
    acpArgs: [],
    installHint: 'npm install -g @agentclientprotocol/claude-agent-acp',
    loginHint: 'claude, then /login',
    dataGoesTo: 'Anthropic (through your Claude Code login)',
    registryId: 'claude-acp',
  },
  {
    id: 'codex-acp',
    name: 'Codex',
    bins: ['codex-acp'],
    acpArgs: [],
    baseBins: ['codex'],
    adapterHint: 'Codex speaks ACP through the codex-acp adapter: npm install -g @agentclientprotocol/codex-acp',
    installHint: 'npm install -g @agentclientprotocol/codex-acp',
    loginHint: 'codex login',
    dataGoesTo: 'OpenAI (or the provider configured in Codex)',
    registryId: 'codex-acp',
  },
  {
    id: 'gemini',
    name: 'Gemini CLI',
    bins: ['gemini'],
    acpArgs: ['--acp'],
    acpHelpMarker: '--acp',
    installHint: 'npm install -g @google/gemini-cli',
    loginHint: 'gemini (choose a login method), then quit',
    dataGoesTo: 'Google',
    registryId: 'gemini',
  },
  {
    id: 'github-copilot-cli',
    name: 'GitHub Copilot CLI',
    bins: ['copilot'],
    acpArgs: ['--acp'],
    acpHelpMarker: '--acp',
    installHint: 'npm install -g @github/copilot',
    loginHint: 'copilot, then /login',
    dataGoesTo: 'GitHub (Microsoft) and the model provider Copilot routes to',
    registryId: 'github-copilot-cli',
  },
  {
    id: 'cursor',
    name: 'Cursor Agent',
    bins: ['cursor-agent'],
    acpArgs: ['acp'],
    acpHelpMarker: 'acp',
    installHint: 'curl https://cursor.com/install -fsS | bash',
    loginHint: 'cursor-agent login',
    dataGoesTo: 'Cursor (Anysphere) and the model provider it routes to',
    registryId: 'cursor',
  },
  {
    id: 'opencode',
    name: 'OpenCode',
    bins: ['opencode'],
    acpArgs: ['acp'],
    acpHelpMarker: 'acp',
    installHint: 'brew install sst/tap/opencode',
    loginHint: 'opencode auth login',
    dataGoesTo: 'The model provider configured in OpenCode',
    registryId: 'opencode',
  },
  {
    id: 'goose',
    name: 'goose',
    bins: ['goose'],
    acpArgs: ['acp'],
    acpHelpMarker: 'acp',
    installHint: 'brew install block-goose-cli',
    loginHint: 'goose configure',
    dataGoesTo: 'The model provider configured in goose',
    registryId: 'goose',
  },
  {
    id: 'qwen-code',
    name: 'Qwen Code',
    bins: ['qwen'],
    acpArgs: ['--acp'],
    acpHelpMarker: '--acp',
    installHint: 'npm install -g @qwen-code/qwen-code',
    loginHint: 'qwen (choose a login method), then quit',
    dataGoesTo: 'Alibaba Cloud (Qwen) or the provider configured in Qwen Code',
    registryId: 'qwen-code',
  },
  {
    id: 'auggie',
    name: 'Auggie CLI',
    bins: ['auggie'],
    acpArgs: ['--acp'],
    acpHelpMarker: '--acp',
    installHint: 'npm install -g @augmentcode/auggie',
    loginHint: 'auggie login',
    dataGoesTo: 'Augment Code',
    registryId: 'auggie',
  },
  {
    id: 'kiro',
    name: 'Kiro CLI',
    bins: ['kiro-cli'],
    acpArgs: ['acp'],
    acpHelpMarker: 'acp',
    installHint: 'see kiro.dev/cli',
    loginHint: 'kiro-cli login',
    dataGoesTo: 'Amazon (AWS)',
    registryId: 'kiro',
  },
  {
    id: 'kimi',
    name: 'Kimi CLI',
    bins: ['kimi'],
    acpArgs: ['acp'],
    acpHelpMarker: 'acp',
    installHint: 'see github.com/MoonshotAI/kimi-cli',
    loginHint: 'kimi, then /login',
    dataGoesTo: 'Moonshot AI',
    registryId: 'kimi',
  },
  {
    id: 'mistral-vibe',
    name: 'Mistral Vibe',
    bins: ['vibe-acp'],
    acpArgs: [],
    baseBins: ['vibe'],
    adapterHint: 'Mistral Vibe speaks ACP through its vibe-acp program.',
    installHint: 'see mistral.ai/vibe',
    loginHint: 'vibe --setup',
    dataGoesTo: 'Mistral AI',
    registryId: 'mistral-vibe',
  },
  {
    id: 'cline',
    name: 'Cline',
    bins: ['cline'],
    acpArgs: ['--acp'],
    acpHelpMarker: '--acp',
    installHint: 'npm install -g cline',
    loginHint: 'cline auth',
    dataGoesTo: 'The model provider configured in Cline',
    registryId: 'cline',
  },
  {
    id: 'factory-droid',
    name: 'Factory Droid',
    bins: ['droid'],
    acpArgs: ['exec', '--output-format', 'acp-daemon'],
    installHint: 'npm install -g droid',
    loginHint: 'droid, then /login',
    dataGoesTo: 'Factory AI and the model provider it routes to',
    registryId: 'factory-droid',
  },
  {
    id: 'pi-acp',
    name: 'pi',
    bins: ['pi-acp'],
    acpArgs: [],
    baseBins: ['pi'],
    adapterHint: 'pi speaks ACP only through the pi-acp adapter: npm install -g pi-acp',
    installHint: 'npm install -g pi-acp',
    loginHint: 'pi, then /login',
    dataGoesTo: 'The model provider configured in pi',
    registryId: 'pi-acp',
  },
];

/** The native Claude Code backend: the user's own `claude` binary, headless, locked to the workbook tools. */
export const NATIVE_CLAUDE_ID = 'claude-code';
